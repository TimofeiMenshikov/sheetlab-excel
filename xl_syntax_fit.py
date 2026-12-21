"""Canonical model answers."""
import json
from collections import Counter
import xl_pipe as syntax
import xl_plan
from xl_cases import put,sha,get

def canonical(s):
    steps=xl_plan.parse(s)
    return json.dumps([[op,src,*args] for op,src,args in steps],ensure_ascii=False,separators=(',',':'),allow_nan=False)

def parse(s,kind):
    text=s.strip()
    if text.startswith('='):return s,'equation'
    try:
        if kind=='pipe':text=syntax.decode(text)
        assert kind in ('pipe','clean')
        return canonical(text),'command'
    except (ValueError,TypeError,OverflowError,RecursionError):
        # A syntax error is an abstention, never a successful no-op.
        return '[','malformed'
