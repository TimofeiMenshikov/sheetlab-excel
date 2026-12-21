"""JSON and prompt utilities for synthetic workbook generation."""
import json, random, math, sys, re, hashlib, os
from collections import Counter
from pathlib import Path
from prompts import create_prompt
ARMS=('manual','direct','code','mine','nex','cli','evo')
BUDGETS=(16,48,96)
def sha(x):
    return hashlib.sha256(x if isinstance(x,bytes) else json.dumps(x,sort_keys=True,ensure_ascii=False).encode()).hexdigest()
def get(p):return json.loads(Path(p).read_bytes())
def put(p,d):
    f=Path(p);f.parent.mkdir(exist_ok=True,parents=True)
    b=json.dumps(d,ensure_ascii=False,separators=(',',':'),allow_nan=False).encode()
    if f.exists():assert b==f.read_bytes(),p
    else:
        t=f.with_suffix('.partial'+str(os.getpid()))
        t.write_bytes(b);t.rename(f)
