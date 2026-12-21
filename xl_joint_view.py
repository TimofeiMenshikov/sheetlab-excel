"""A common text interface: no Cell/Sheet type or family labels in model inputs."""
import re
from xl_cases import sha
import xl_plan
from xl_plan_ablate import _COMPACT
INSTRUCTION="""Complete the Excel request in the target range. Choose ONE output, without explanation.
For a calculation return only an English Excel formula starting with = for the top left target cell. Use commas and $ anchors. It fills down and across.
For restructuring data use the following interface instead.
"""+_COMPACT
def convert(text,lead=''):
    q=text.split('\nTask: ',1)[1]
    h,addr=q.rsplit('\nTarget: ',1)
    if '. Formula for ' in addr:
        addr=addr.rsplit('. Formula for ',1)[0]
    else:
        assert addr.endswith('.\nJSON plan:')
        addr=addr[:-len('.\nJSON plan:')]
    return INSTRUCTION+'\nTask: '+(lead.strip()+' ' if lead else '')+h+'\nTarget: '+addr+'\nAnswer:'
def adapt(row,k,lead=''):
    prompt=convert(row['prompt'],lead)
    assert row['formula'].lstrip().startswith('[' if k in ('P','S') else '=')
    return dict(row,origin=row['id'],id=sha(prompt)[:20],prompt=prompt,group=k)
def actions(row):
    return [s[0] for s in xl_plan.parse(row['formula'])] if row['formula'].startswith('[') else [row['family']]
def schedule(boot=False):
    import random
    out=[]
    for i in range(10):
        block=list(('B'*8+'E'*16 if boot else 'E'*24)+'W'*34+'P'*12+'S'*26)
        random.Random(140589+i).shuffle(block)
        out+=block
    return out
def hint(row):
    # Expose only structural cues; do not reveal a single literal, address or formula.
    b=row['books'][0]
    h,w=len(b['expected']),len(b['expected'][0])
    if row['formula'].startswith('['):
        return 'Try a JSON plan. Suggested actions, in order: '+', '.join(actions(row))+'. Supply the ranges and all arguments yourself.'
    funcs=list(dict.fromkeys(re.findall(r'\b([A-Z]+)\(',row['formula'])))
    return ('Try a formula. Its shape after filling is '+str(h)+' by '+str(w)+
        ('. Potentially useful functions: '+', '.join(funcs)+'.' if funcs else '. Simple arithmetic is sufficient.'))
