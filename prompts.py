"""Training and evaluation share a single context renderer. No answer files or prior solutions."""
import hashlib, json, os, re, warnings, datetime
from pathlib import Path
from openpyxl import load_workbook
from openpyxl.utils import get_column_letter,range_boundaries
ROOT=Path("public/all_data_912_v0.1")
def sha(path):
    with open(path,"rb") as f:return hashlib.file_digest(f,"sha256").hexdigest()
def save(path,data):
    p=Path(path);s=json.dumps(data,ensure_ascii=False,allow_nan=False,indent=2)
    if p.exists():assert p.read_text()==s,path
    else:
        tmp=p.with_suffix(".writing")
        tmp.write_text(s)
        tmp.rename(p)
def field(v):
    if v is None:return ""
    if isinstance(v,float):v=round(v,5)
    if isinstance(v,datetime.datetime) and v.time()==datetime.time():v=v.date()
    return ' '.join(str(v).replace('|','/').replace('<|','< ').split())[:42]
def bounds(pos,default):
    s=pos.split(',')[0].strip().strip("'")
    if '!' in s:
        tab,s=s.rsplit('!',1)
        tab=tab.strip("'")
    else:tab=default
    return tab,s.strip("'").replace('$','')
def create_prompt(instruction,sheets,position,dimensions=None):
    tab,rg=bounds(position,next(iter(sheets)))
    cell=rg.split(':')[0]
    content=[]
    for name in sorted(sheets,key=lambda n:n!=tab)[:4]:
        rows=sheets[name]
        h,w=dimensions[name] if dimensions else (len(rows),max(map(len,rows),default=1))
        try: col=range_boundaries(rg)[0] or 1
        except ValueError:col=1
        if w>16 and name==tab and col>16:
            cols=list(range(4))+list(range(max(4,col-10),min(w,col+2)))
        else:cols=list(range(min(w,16)))
        lab='|'.join(get_column_letter(j+1) for j in cols)
        content.extend([f'[{name}] {h} rows, {w} cols',lab])
        for i,row in enumerate(rows[:8]):
            part='|'.join(field(row[j]) if j<len(row) else '' for j in cols)
            if part.strip('| '):content.append(f'{i+1}:{part}')
    tables='\n'.join(content)[:2450]
    question=' '.join(instruction.split()).replace('<|','< ')[:1450]
    return ("Write one Excel formula in English, using commas. Reply only with the formula starting with =. "
            "Use $ for fixed references. Your formula goes into the first target cell and is filled down and across the target range.\n"
            f"Task: {question}\nWorkbook preview:\n{tables}\nTarget: {tab}!{rg}. Formula for {cell}:")
def one(x):
    uid=str(x["id"])
    assert re.fullmatch(r'[A-Za-z0-9._-]+',uid) and '..' not in uid
    cases=sorted((ROOT/'spreadsheet'/uid).glob('*_input.xlsx'))
    assert cases
    item=dict(id=uid,kind=x["instruction_type"].split('-')[0],n=len(cases),files=[v.name for v in cases])
    try:
        wb=load_workbook(cases[0],read_only=True,data_only=True,keep_links=False)
        try:
            tab,_=bounds(x['answer_position'],wb.sheetnames[0])
            sheets={};dims={}
            for name in sorted(wb.sheetnames,key=lambda n:n!=tab)[:4]:
                ws=wb[name]
                dims[name]=(ws.max_row or 1,ws.max_column or 1)
                sheets[name]=list(ws.iter_rows(min_row=1,max_row=8,max_col=min(160,ws.max_column or 16),values_only=True))
            item.update(prompt=create_prompt(x['instruction'],sheets,x['answer_position'],dims),first=wb.sheetnames[0])
        finally:wb.close()
    except Exception as e:item.update(error=type(e).__name__)
    return item
def prepare():
    from concurrent.futures import ProcessPoolExecutor
    import collections
    data=json.loads((ROOT/'dataset.json').read_text())
    assert len(data)==len(set(str(x['id']) for x in data))==912
    # Fixed identifier-based partition. No workbook content or scores are used.
    data.sort(key=lambda x:hashlib.sha256(('ss14-v1:'+str(x['id'])).encode()).digest())
    with ProcessPoolExecutor(4) as pool:
        out=[]
        for i,row in enumerate(pool.map(one,data,chunksize=3)):
            row['split']='dev' if i<96 else 'test'
            out.append(row)
            if len(out)%100==0:print('prepared',len(out),flush=True)
    save('prompts.json',out)
    desc=dict(dataset=sha(ROOT/'dataset.json'),prompt_sha=sha('prompts.json'),code=sha(__file__),n=len(out),
        cases=sum(x['n'] for x in out),errors=collections.Counter(x['error'] for x in out if 'error'in x),
        by_split={k:dict(n=sum(x['split']==k for x in out),types=collections.Counter(x['kind'] for x in out if x['split']==k),
          cases=sum(x['n'] for x in out if x['split']==k)) for k in ('dev','test')})
    save('manifest.json',desc);print(desc,flush=True)
if __name__=='__main__':prepare()
