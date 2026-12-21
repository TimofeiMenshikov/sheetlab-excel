"""One independent Qwen3.5-4B LoRA run or untuned baseline, then test inference."""
import argparse
from pathlib import Path
from xl_cases import get, put, sha
import xl_joint_view as joint


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('--base',required=True,type=Path)
    parser.add_argument('--data',type=Path)
    parser.add_argument('--out',required=True,type=Path)
    args=parser.parse_args()
    if not __debug__:
        raise RuntimeError('Assertions must be enabled')
    import torch
    from transformers import AutoTokenizer
    from xl_train import init,load_model,lora_model,Policy,params,chunks
    assert torch.cuda.is_available() and torch.cuda.is_bf16_supported()
    test=[r for r in get('prompts.json') if r['split']=='test']
    assert len(test)==816
    args.out.mkdir(parents=True,exist_ok=False)
    init()
    tok=AutoTokenizer.from_pretrained(args.base,local_files_only=True,padding_side='left')
    model=load_model(args.base,torch,torch.bfloat16)
    model.requires_grad_(False)
    if args.data:
        dataset=get(args.data)
        rows=dataset['rows']
        assert len(rows)==2000 and dataset['sha256']==sha(rows) and dataset['checks']==6000
        assert not {joint.convert(x['prompt']) for x in test}&{r['prompt'] for r in rows}
        model=lora_model(model)
    p=Policy(model.cuda(),tok)
    if args.data:
        opt=torch.optim.AdamW(params(model),lr=0.0001,weight_decay=0.)
        init()
        for i,batch in enumerate(chunks(rows,8),1):
            p.step(opt,batch)
            if i%25==0:
                print('SFT',i,flush=True)
        model.save_pretrained(args.out/'adapter',safe_serialization=True)
        del opt
    answers=[]
    for r in test:
        head=p.prompt({'prompt':joint.convert(r['prompt'])})
        _,text,eos=p.sample([head],limit=112)[0]
        answers.append(dict(id=r['id'],text=text,eos=eos))
    put(args.out/'answers.json',answers)


if __name__=='__main__':
    main()
