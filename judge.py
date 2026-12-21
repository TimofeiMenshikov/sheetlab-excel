"""Offline pass@1 judge for SpreadsheetBench v1, using cached XLSX values only.

The main score mirrors the value and position checks at
https://github.com/RUCKBReasoning/SpreadsheetBench/blob/e2758ac01c6c52efc746bf0d53b2fd01dbc42dd2/evaluation/evaluation.py
Hard and soft averaging follow section 2.4 of https://arxiv.org/abs/2406.14991.
Each instruction must have ONE submitted solution applied to all its cases.
A directory of final workbooks cannot by itself prove how often a model ran.

Use actual answer files, not a hard-coded three, and compare model outputs,
not the example input path left in that revision. RGB and literal Excel number
format are optional diagnostics, never part of the main score. As upstream,
an uncached formula read with data_only=True appears blank. --audit-cache also
reports a conservative score treating these unknowns as failures. No Office
process, formula evaluator, macros, external links or submitted code are run.
"""
import argparse
from collections import Counter, defaultdict
from contextlib import closing
import datetime as dt
import hashlib
import json
import math
from pathlib import Path
import re
import sys
from xml.etree import ElementTree as ET

import openpyxl
from openpyxl.utils.cell import coordinate_to_tuple, range_boundaries

REVISION = "e2758ac01c6c52efc746bf0d53b2fd01dbc42dd2"
ADDRESS = r"\$?[A-Za-z]{1,3}\$?[1-9][0-9]{0,6}"
REGION = re.compile(rf"{ADDRESS}(?::{ADDRESS})?")
XML = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def normalize(value):
    """Match upstream coercions, including booleans and time string slicing."""
    if value is None or value=="":
        return None
    if isinstance(value,dt.datetime):
        span = value-dt.datetime(1899,12,30)
        return round(span.days+span.seconds/86400.0,0)
    if isinstance(value,dt.time):
        return str(value)[:-3]
    if isinstance(value,(int,float,str)):
        try:
            return round(float(value),2)
        except ValueError:
            pass
    return value


def values_equal(left,right):
    a,b = normalize(left),normalize(right)
    return type(a) is type(b) and a==b


def positions(answer_position):
    """Parse comma-separated single cells or inclusive A1 rectangles.

    Preserve the gold workbook's first sheet as default for EACH unqualified
    range. Also accept absolute references, whitespace and quoted sheet names.
    Invalid and reversed ranges must not vacuously pass.
    """
    if not isinstance(answer_position,str) or not answer_position.strip():
        raise ValueError("Missing answer_position")
    # Split outside quotes. Excel escapes an apostrophe in a sheet name by doubling it.
    parts,quoted,start,i = [],False,0,0
    while i<len(answer_position):
        c = answer_position[i]
        if quoted and answer_position.startswith("''",i):
            i += 2
            continue
        if c=="'" and (quoted or not answer_position[start:i].strip() or
                       answer_position[start:i].rstrip().endswith("!")):
            quoted = not quoted
        if c=="," and not quoted:
            parts.append(answer_position[start:i])
            start = i+1
        i += 1
    parts.append(answer_position[start:])
    result = []
    for part in parts:
        name,mark,where = part.strip().rpartition("!")
        name = name.strip().strip("'").replace("''","'") if mark else None
        address = where.strip().strip("'").strip()
        if not REGION.fullmatch(address) or name=="":
            raise ValueError("Invalid answer range")
        c1,r1,c2,r2 = range_boundaries(address.upper())
        if not (1<=r1<=r2<=1048576 and 1<=c1<=c2<=16384):
            raise ValueError("Invalid range boundaries")
        result.append((name,(c1,r1,c2,r2)))
    return result


def rgb(color):
    raw = getattr(color,"rgb",None)
    return raw[-6:] if isinstance(raw,str) else "000000"


def colors(cell):
    fill = getattr(cell,"fill",None)
    font = getattr(cell,"font",None)
    return (rgb(getattr(fill,"fgColor",None)),rgb(getattr(fill,"bgColor",None)),
            rgb(getattr(font,"color",None)))


def number_format(cell):
    return getattr(cell,"number_format",None) or "General"


def rows(ws,box):
    """Stream exact coordinates, filling implicit blanks past the used area."""
    c1,r1,c2,r2 = box
    blank = (None,)*(c2-c1+1)
    stream = ws.iter_rows(min_row=r1,max_row=r2,min_col=c1,max_col=c2)
    try:
        for _ in range(r1,r2+1):
            yield next(stream,blank)
    finally:
        if hasattr(stream,"close"):
            stream.close()


def cache_info(book,rectangles):
    """Inspect formula cache presence without parsing or executing formula text.

    A cached string result is allowed to be empty. An empty numeric <v/> is
    what openpyxl typically writes for an unevaluated formula.
    """
    count,missing = 0,0
    for name,boxes in rectangles.items():
        path = book[name]._worksheet_path
        with book._archive.open(path) as xml:
            for _,node in ET.iterparse(xml,events=("end",)):
                if node.tag==XML+"c":
                    if node.find(XML+"f") is not None:
                        row,col = coordinate_to_tuple(node.attrib["r"])
                        if any(a<=col<=c and b<=row<=d for a,b,c,d in boxes):
                            count += 1
                            cached = node.find(XML+"v")
                            if cached is None or (not cached.text and node.get("t")!="str"):
                                missing += 1
                    node.clear()
                elif node.tag==XML+"row":
                    node.clear()
    return dict(formulas=count,uncached=missing)


def _judge(pred_path,gold_path,answer_position,*,details,audit_cache=False):
    result = dict(passed=False,status="invalid_position",positions=0,matching_positions=0,
                  colors_match=False,number_formats_match=False)
    try:
        specs = positions(answer_position)
        result["positions"] = sum((c-a+1)*(d-b+1) for _,(a,b,c,d) in specs)
        if pred_path is None or (isinstance(pred_path,(str,Path)) and not Path(pred_path).is_file()):
            result["status"] = "missing_prediction"
            return result
        result["status"] = "invalid_gold"
        def opened(path):
            return closing(openpyxl.load_workbook(path,data_only=True,read_only=True,keep_links=False,
                                                  keep_vba=False))
        with opened(gold_path) as gold:
            rectangles = defaultdict(list)
            for sheet,box in specs:
                name = sheet if sheet is not None else gold.sheetnames[0]
                if name not in gold.sheetnames:
                    result["status"] = "missing_gold_sheet"
                    return result
                rectangles[name].append(box)
            if audit_cache:
                result["gold_cache"] = cache_info(gold,rectangles)
            result["status"] = "invalid_prediction"
            with opened(pred_path) as pred:
                if not set(rectangles).issubset(pred.sheetnames):
                    result["status"] = "missing_prediction_sheet"
                    return result
                if audit_cache:
                    result["prediction_cache"] = cache_info(pred,rectangles)
                style_ok,format_ok = True,True
                for name,boxes in rectangles.items():
                    for box in boxes:
                        left,right = rows(gold[name],box),rows(pred[name],box)
                        for src,dst in zip(left,right,strict=True):
                            for a,b in zip(src,dst,strict=True):
                                ok = values_equal(getattr(a,"value",None),getattr(b,"value",None))
                                if not details and not ok:
                                    result["status"] = "value_mismatch"
                                    return result
                                result["matching_positions"] += int(ok)
                                if details:
                                    style_ok = style_ok and colors(a)==colors(b)
                                    format_ok = format_ok and number_format(a)==number_format(b)
                ok = result["matching_positions"]==result["positions"]>0
                result.update(passed=ok,status="ok" if ok else "value_mismatch",
                              colors_match=style_ok,number_formats_match=format_ok)
    except Exception as exc:
        # Never include the contents of a reference cell or untrusted text in summaries.
        result.update(passed=False,error=type(exc).__name__)
    return result


def compare(pred_path,gold_path,answer_position,instruction_type):
    """Official cached-value criterion. instruction_type does not change it."""
    return _judge(pred_path,gold_path,answer_position,details=False)["passed"]


def compare_details(pred_path,gold_path,answer_position,instruction_type,*,audit_cache=False):
    """Case result with separate static RGB, number format and optional cache checks."""
    result = _judge(pred_path,gold_path,answer_position,details=True,audit_cache=audit_cache)
    if audit_cache:
        result["cache_checked_pass"] = result["passed"] and not any(
            result[k]["uncached"] for k in ("gold_cache","prediction_cache"))
    return result


def metadata(path):
    text = Path(path).read_text(encoding="utf-8-sig")
    try:
        items = json.loads(text)
    except json.JSONDecodeError:
        items = [json.loads(line) for line in text.splitlines() if line.strip()]
    if isinstance(items,dict):
        items = [items] if "id" in items else items.get("data")
    if not isinstance(items,list) or not items:
        raise ValueError("Expected a nonempty JSON array or JSONL metadata")
    seen = set()
    for item in items:
        key = str(item["id"])
        if key in seen or not key or key in (".","..") or re.search(r"[/\\\x00]",key):
            raise ValueError("Duplicate or invalid task id")
        seen.add(key)
        if not isinstance(item["instruction_type"],str) or not isinstance(item["answer_position"],str):
            raise ValueError(f"Bad metadata for {key}")
    return items


def task_score(item,gold_root,output_root,*,audit_cache=False,flat=False):
    key = str(item["id"])
    pattern = re.compile(r"([1-9][0-9]*)_"+re.escape(key)+r"_answer\.xlsx",re.I)
    folder = Path(gold_root)/key
    if not folder.is_dir():
        raise FileNotFoundError(f"No gold folder for task {key}")
    found = sorted((int(m[1]),path) for path in folder.iterdir()
                   if (m:=pattern.fullmatch(path.name)) and path.is_file())
    if not found or len({i for i,_ in found})!=len(found):
        raise ValueError(f"Missing or duplicate reference cases for task {key}")
    destination = Path(output_root) if flat else Path(output_root)/key
    cases = []
    for i,answer in found:
        pred = destination/f"{i}_{key}_output.xlsx"
        case = compare_details(pred,answer,item["answer_position"],item["instruction_type"],
                               audit_cache=audit_cache)
        cases.append(dict(index=i,**case))
    checks = [int(c["passed"]) for c in cases]
    return dict(id=item["id"],instruction_type=item["instruction_type"],cases=cases,
                test_case_results=checks,hard_restriction=int(all(checks)),
                soft_restriction=sum(checks)/len(checks))


def aggregate(tasks,*,audit_cache=False):
    """Soft is a macro-average over instructions, not a pooled case rate."""
    if not tasks:
        raise ValueError("No tasks to evaluate")
    cases = [case for t in tasks for case in t["cases"]]
    hard = sum(t["hard_restriction"] for t in tasks)
    soft = math.fsum(t["soft_restriction"] for t in tasks)
    passed = sum(c["passed"] for c in cases)
    report = dict(tasks=len(tasks),cases=len(cases),strict_correct=hard,
                  strict_pass_at_1=hard/len(tasks),weak_pass_at_1=soft/len(tasks),
                  cases_correct=passed,case_accuracy=passed/len(cases),
                  positions=sum(c["positions"] for c in cases),
                  matching_positions=sum(c["matching_positions"] for c in cases),
                  status=Counter(c["status"] for c in cases))
    def extra(test):
        rates = [sum(test(c) for c in t["cases"])/len(t["cases"]) for t in tasks]
        return dict(strict_pass_at_1=rates.count(1.0)/len(tasks),
                    weak_pass_at_1=math.fsum(rates)/len(tasks))
    report["values_and_rgb"] = extra(lambda c:c["passed"] and c["colors_match"])
    report["values_rgb_and_number_format"] = extra(
        lambda c:c["passed"] and c["colors_match"] and c["number_formats_match"])
    if audit_cache:
        report["cache_checked"] = extra(lambda c:c["cache_checked_pass"])
        for src in ("gold_cache","prediction_cache"):
            report[src+"_missing_cases"] = sum(c.get(src,{}).get("uncached",0)>0 for c in cases)
            report[src+"_inspected_cases"] = sum(src in c for c in cases)
    return report


def evaluate(metadata_path,gold_root,output_root,*,audit_cache=False,flat=False):
    items = metadata(metadata_path)
    tasks,groups = [],defaultdict(list)
    for item in items:
        task = task_score(item,gold_root,output_root,audit_cache=audit_cache,flat=flat)
        tasks.append(task)
        groups[task["instruction_type"]].append(task)
    return dict(**aggregate(tasks,audit_cache=audit_cache),upstream_revision=REVISION,
                openpyxl_version=openpyxl.__version__,judge_sha256=hashlib.sha256(Path(__file__).read_bytes()).hexdigest(),
                metadata_sha256=hashlib.sha256(Path(metadata_path).read_bytes()).hexdigest(),
                by_instruction_type={k:aggregate(v,audit_cache=audit_cache) for k,v in sorted(groups.items())},
                results=tasks)


def main():
    parser = argparse.ArgumentParser(description=__doc__,formatter_class=argparse.RawDescriptionHelpFormatter)
    parser.add_argument("--metadata","--meta",type=Path,required=True,help="Dataset or subset in JSON or JSONL")
    parser.add_argument("--gold-root","--gold",type=Path,required=True,help="Root containing ID/i_ID_answer.xlsx")
    parser.add_argument("--output-root","--pred-root","--state",type=Path,required=True,
                        help="Root containing ID/i_ID_output.xlsx. Missing predictions fail.")
    parser.add_argument("--flat",action="store_true",help="Look for output files directly under output-root")
    parser.add_argument("--audit-cache",action="store_true",help="Also report failures for uncached target formulas")
    parser.add_argument("--summary","--out",type=Path,help="Write the JSON report here, otherwise use stdout")
    args = parser.parse_args()
    result = evaluate(args.metadata,args.gold_root,args.output_root,audit_cache=args.audit_cache,flat=args.flat)
    blob = json.dumps(result,ensure_ascii=False,allow_nan=False,indent=2)+"\n"
    if args.summary:
        with args.summary.open("x",encoding="utf-8") as file:
            file.write(blob)
        print(json.dumps({k:v for k,v in result.items() if k not in ("results","by_instruction_type")}))
    else:
        sys.stdout.write(blob)


if __name__=="__main__":
    main()
