"""Portable reassembly of the mixed training arms, without the server job manager."""
import argparse
from pathlib import Path

import xl_easy_data as easy
import xl_formula_wide as wide
import xl_plan_data as plans
import xl_sheet_wide as sheets
import xl_scale_data as scale
import xl_joint_view as joint
import xl_scale_focus as focus
from xl_cases import put, sha
from xl_dsl_data import _books
from verify import check


def build(method):
    if method not in ('manual','nex','focus'):
        raise ValueError(method)
    if method != 'manual' and not Path('prompts.json').is_file():
        raise FileNotFoundError('Prepare SpreadsheetBench development inputs with prompts.py')
    pools = {k:m.generate() for k,m in zip('EWPS',(easy,wide,plans,sheets))}
    sampler = scale._Sampler(method != 'manual',1405)
    rows=[]
    for group in joint.schedule()+scale._extension('mix'):
        row,lead = sampler.pick(group,pools[group])
        sampler.observe(row,lead)
        rows.append(row)
    if method=='focus':
        # Reuse the mixed stream rather than the unavailable archived command bank.
        fresh,hints=focus._fresh()
        limits={k:focus._mask(k) for k in 'PS'}
        seen={k:0 for k in 'PS'}
        inserted=[]
        for i,row in enumerate(rows):
            k=row['group']
            if k not in seen:
                continue
            if seen[k] in limits[k]:
                rows[i]=fresh[k].pop(0)
                inserted.append(rows[i])
            seen[k]+=1
        assert len(inserted)==320 and sum(r['id'] in hints for r in inserted)==160
    scale._check_quota('mix',rows)
    assert len(_books(rows))==6000 and len({r['prompt'] for r in rows})==2000
    return rows


def main():
    if not __debug__:
        raise RuntimeError('Assertions must be enabled')
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('method', choices=['manual','nex','focus'])
    parser.add_argument('--out',required=True,type=Path)
    args=parser.parse_args()
    if args.out.exists():
        raise FileExistsError(args.out)
    rows=build(args.method)
    count=check(rows)
    put(args.out,dict(method=args.method,checks=count,sha256=sha(rows),rows=rows))
    print(args.method,len(rows),count)


if __name__=='__main__':
    main()
