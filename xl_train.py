"""Portable text-only SFT path with the original selected-token gradient."""
import random
import torch
from torch.nn import functional as F
import xl_pipe
from xl_syntax_fit import canonical
from verify import require

RANK=16
SEED=1405

def is_vision(name):
    return any(s in name.split(".") for s in ("visual","vision_model","vision_tower","vision_encoder"))


def branch(name):
    if is_vision(name):
        return "vision"
    if "embed_tokens" in name:
        return "embedding"
    if "lm_head" in name:
        return "lm_head"
    for component in ("linear_attn","self_attn","mlp"):
        if component in name.split("."):
            return component
    if "norm" in name:
        return "normalization"
    return "language_other"


def load_model(base,torch,dtype):
    from transformers import Qwen3_5ForConditionalGeneration
    model,info=Qwen3_5ForConditionalGeneration.from_pretrained(
        base,dtype=dtype,attn_implementation="sdpa",local_files_only=True,
        use_safetensors=True,output_loading_info=True)
    for name in ("missing_keys","mismatched_keys","error_msgs"):
        issues=info.get(name) if isinstance(info,dict) else getattr(info,name,None)
        require(not issues,f"Weight load {name}: {str(issues)[:200]}")
    return model


def logprobs(model, ids, mask, idx):
    """Return [B, K, vocab] raw logits at absolute input positions idx."""
    import torch
    require(ids.ndim == 2 and ids.shape == mask.shape and idx.ndim == 1 and
            idx.numel() > 0 and idx.dtype == torch.long and ids.dtype == torch.long and
            ids.is_cuda and ids.device == mask.device == idx.device, 'Invalid selected-logit inputs')
    # Both pinned Transformers models project only selected columns at lm_head.
    # Do not materialize or upcast a dense [batch, full context, vocab] buffer.
    with torch.autocast(device_type='cuda', dtype=torch.bfloat16):
        y = model(input_ids=ids, attention_mask=mask, logits_to_keep=idx,
                  use_cache=False, return_dict=True).logits
    require(y.ndim == 3 and y.shape[:2] == (ids.shape[0], idx.numel()), 'Unexpected sparse logits shape')
    return y

def chunks(seq,n):
    for i in range(0,len(seq),n):yield seq[i:i+n]
def tensor(v):return torch.tensor(v,dtype=torch.long,device='cuda:0')
def pad_left(rows,pad):
    w=max(map(len,rows))
    return (tensor([[pad]*(w-len(r))+r for r in rows]),tensor([[0]*(w-len(r))+[1]*len(r) for r in rows]))
def init(seed=SEED):
    random.seed(seed);torch.manual_seed(seed)

def params(model):
    return [p for p in model.parameters() if p.requires_grad]


def lora_model(model):
    from peft import get_peft_model, LoraConfig, TaskType
    targets = [name for name,mod in model.named_modules()
               if isinstance(mod,torch.nn.Linear) and branch(name) in ("self_attn","linear_attn","mlp")]
    require(targets and {branch(k) for k in targets}=={"self_attn","linear_attn","mlp"},
            "Could not identify all Qwen language projections")
    config = LoraConfig(r=RANK,lora_alpha=RANK,lora_dropout=0,bias="none",
                        target_modules=targets,task_type=TaskType.CAUSAL_LM)
    model = get_peft_model(model,config)
    return model


class Policy:
    def __init__(self,model,tok):
        self.m=model
        self.t=tok
        self.micro=2
        self.pad=tok.pad_token_id
        self.eos=[tok.eos_token_id,248044]

    def prompt(self,row):
        text=xl_pipe.convert(row['prompt'],'clean')
        head=self.t.apply_chat_template([dict(role='user',content=text)],tokenize=False,
                                       add_generation_prompt=True,enable_thinking=False)
        return self.t.encode(head,add_special_tokens=False)

    def gold(self,text):
        if text.startswith('['):
            text=canonical(text)
        return self.t.encode(text,add_special_tokens=False)+[self.eos[0]]

    def sample(self,heads,k=1,limit=72):
        self.m.eval()
        args=dict(do_sample=k>1,num_beams=1,use_cache=True,max_new_tokens=limit,disable_compile=True,
                  eos_token_id=self.eos,pad_token_id=self.pad,repetition_penalty=1.)
        if k>1:args.update(temperature=1.,top_p=1.,top_k=0,typical_p=1.,min_p=None,num_return_sequences=k)
        prompts,ms=pad_left(heads,self.pad)
        with torch.no_grad():
            ids=self.m.generate(input_ids=prompts,attention_mask=ms,**args)
        result=[]
        for seq in ids[:,prompts.shape[1]:].tolist():
            end=next((i for i,w in enumerate(seq) if w in self.eos),len(seq))
            result.append((seq[:end+1],self.t.decode(seq[:end],skip_special_tokens=False,clean_up_tokenization_spaces=False),end<len(seq)))
        assert len(result)==len(heads)*k
        return result
    def back(self,seqs,den):
        # Right padding, next-token targets, no gradient on prompt tokens.
        for batch in chunks(sorted(seqs,key=lambda z:len(z[0])),self.micro):
            w=max(len(x)+len(y) for x,y,_ in batch)
            xy=[];mask=[];cols=[];rows=[];targets=[];coeff=[]
            for j,(x,y,weight) in enumerate(batch):
                pad=w-len(x)-len(y)
                xy.append(x+y+[self.pad]*pad);mask.append([1]*(w-pad)+[0]*pad)
                cols.extend(range(len(x)-1,len(x)+len(y)-1));rows.extend([j]*len(y));targets.extend(y);coeff.extend([weight]*len(y))
            assert w<=1024
            used=sorted(set(cols));at={v:i for i,v in enumerate(used)}
            logits=logprobs(self.m,tensor(xy),tensor(mask),tensor(used))
            pred=logits[tensor(rows),tensor([at[c] for c in cols])].float()
            loss=(F.cross_entropy(pred,tensor(targets),reduction='none')*torch.tensor(coeff,device='cuda')).sum()/den
            assert torch.isfinite(loss)
            loss.backward()

    def step(self,optim,batch):
        self.m.eval()
        optim.zero_grad(set_to_none=True)
        pairs=[(self.prompt(r),self.gold(r['formula']),1.) for r in batch]
        self.back(pairs,sum(len(y) for _,y,_ in pairs))
        torch.nn.utils.clip_grad_norm_(params(self.m),1.,error_if_nonfinite=True)
        optim.step()
