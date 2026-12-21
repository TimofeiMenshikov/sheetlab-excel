"""Train-only scenario induction from public development inputs (no target values)."""
import re, json, hashlib, random
from collections import Counter
from pathlib import Path
CODES=['sum','count','mean','sum2','count2','key','if','money']
PATS=[r'\bsum\b|total|subtotal|add up',r'count|many|frequen',r'average|mean',r'sumifs|sum.*(and|both|criteria)',r'countifs|count.*(and|both|criteria)',r'look.?up|match|retrieve|find|search|return',r'if\b|condition|criteria|depend|based on',r'product|times|multipl|price|cost|sales|value|amount']
def mine():
    data=Path('prompts.json').read_bytes()
    assert hashlib.sha256(data).hexdigest()==json.loads(Path('manifest.json').read_text())['prompt_sha']
    rows=[r for r in json.loads(data) if r['split']=='dev' and r['kind']=='Cell']
    assert len(rows)==60
    words=Counter(); hits=Counter(); starts=Counter(); sizes=[]
    terms='invoice price order cost sales name employee item product quantity team code project hours status department student account report region month customer amount staff category group date office target payment time list'.split()
    for r in rows[:25]:
        q=r['prompt'].split('Task: ',1)[1].split('Workbook preview:',1)[0].strip().lower()
        sizes.append(len(q.split()))
        starts[q.split()[0]]+=1
        for word in terms:words[word]+=int(bool(re.search(r'\b'+word+r's?\b',q)))
        for k,pat in zip(CODES,PATS):hits[k]+=int(bool(re.search(pat,q)))
    return dict(n=25,signals=dict(hits),terms=[x for x in words.most_common(14) if x[1]],question_beginning=[w for w,n in starts.most_common(6) if w.isalpha()],median_words=sorted(sizes)[12],sha=hashlib.sha256(json.dumps([r['id'] for r in rows[:25]]).encode()).hexdigest())
if __name__=='__main__':print(mine())
