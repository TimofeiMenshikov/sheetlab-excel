"""One fixed output per test request, evaluated on every reference variant."""
import argparse
import json
from pathlib import Path
from tempfile import TemporaryDirectory
import calc
import judge
import prompts
import xl_plan
from verify import recalculate
from xl_cases import get
from xl_syntax_fit import parse


def run(item,answer,root):
    uid=str(item['id'])
    ss=prompts.ROOT/'spreadsheet'
    if answer['eos']:
        text,kind=parse(answer['text'],'clean')
        if kind!='malformed':
            for src in sorted((ss/uid).glob('*_input*.xlsx')):
                prefix=src.name.split('_',1)[0]
                if not prefix.isdigit():
                    continue
                out=root/f'{int(prefix)}_{uid}_output.xlsx'
                wb=calc.fresh(src)
                try:
                    for table,box in judge.positions(item['answer_position']):
                        if kind=='command':
                            xl_plan.apply(wb,table,box,text)
                        else:
                            calc.fill(wb,table or wb.sheetnames[0],box,calc.extract(text))
                    if kind=='command':
                        wb.save(out)
                    else:
                        with TemporaryDirectory() as d:
                            path=Path(d)/out.name
                            wb.save(path)
                            recalculate([path],root)
                except (ValueError,TypeError,ArithmeticError,IndexError,KeyError):
                    continue
                finally:
                    wb.close()
    return judge.task_score(item,ss,root,flat=True)


def main():
    parser=argparse.ArgumentParser(description=__doc__)
    parser.add_argument('answers',type=Path)
    args=parser.parse_args()
    items={str(r['id']):r for r in judge.metadata(prompts.ROOT/'dataset.json')}
    test={x['id'] for x in get('prompts.json') if x['split']=='test'}
    answers=get(args.answers)
    if len(answers)!=816 or {r['id'] for r in answers}!=test or len(test)!=816:
        raise ValueError('Expected exactly one prediction per test row')
    results=[]
    for answer in answers:
        with TemporaryDirectory() as tmp:
            results.append(run(items[answer['id']],answer,Path(tmp)))
    print(json.dumps(judge.aggregate(results),indent=2))


if __name__=='__main__':
    main()
