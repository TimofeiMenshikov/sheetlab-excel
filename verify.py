"""Verification of synthetic workbook triples. Recalculate formulas in LibreOffice."""
import math, tempfile, subprocess, shutil, os
from pathlib import Path
import openpyxl
from openpyxl.utils import range_boundaries
import calc
import xl_plan_data


def require(ok, message):
    if not ok:
        raise ValueError(message)


def workbook(calc, r, formula):
    """Never place two predictions in one workbook or execute arbitrary text."""
    target, region = r["answer_position"].split("!")
    box = range_boundaries(region)
    x,y,x2,y2 = box
    gold = r["expected"]
    require(len(gold)==y2-y+1 and all(len(line)==x2-x+1 for line in gold), "Invalid target dimensions")
    wb = openpyxl.Workbook()
    wb.remove(wb.active)
    for name, grid in r["sheets"].items():
        sheet = wb.create_sheet(name)
        for i,line in enumerate(grid,1):
            for j,value in enumerate(line,1):
                if value is not None:
                    calc.literal(sheet.cell(i,j),value)
    require(all(wb[target].cell(i,j).value is None for i in range(y,y2+1) for j in range(x,x2+1)),
            "Target not blank")
    calc.fill(wb,target,box,formula)
    names = {name.casefold() for name in wb.sheetnames}
    for i in range(y,y2+1):
        for j in range(x,x2+1):
            cell = wb[target].cell(i,j)
            require(cell.data_type=="f", "Invalid translated formula")
            calc.formula(cell.value,names)
    return wb


def matches(actual, expected):
    if actual in (None,"") and expected in (None,""):
        return True
    if type(actual) in (float,int) and type(expected) in (float,int):
        return math.isclose(actual,expected,rel_tol=1e-8,abs_tol=1e-7)
    return type(actual)==type(expected) and actual==expected


def compare(path, r):
    target, region = r["answer_position"].split("!")
    x,y,x2,y2 = range_boundaries(region)
    data = openpyxl.load_workbook(path,data_only=True,keep_links=False)
    try:
        require(target in data.sheetnames, "Calc dropped a sheet")
        cells = list(data[target].iter_rows(min_row=y,min_col=x,max_row=y2,max_col=x2))
        matched = errors = blank = 0
        for line, gold in zip(cells,r["expected"],strict=True):
            for cell, value in zip(line,gold,strict=True):
                errors += cell.data_type=="e"
                blank += cell.value in (None,"")
                matched += cell.data_type!="e" and matches(cell.value,value)
        return matched,errors,blank
    finally:
        data.close()



def recalculate(paths, dest):
    exe=shutil.which("soffice")
    if not exe:
        raise RuntimeError("LibreOffice (soffice) is required for formula validation")
    with tempfile.TemporaryDirectory() as home:
        subprocess.run([exe,"-env:UserInstallation="+(Path(home)/"profile").as_uri(),
                        "--headless","--norestore","--convert-to","xlsx","--outdir",str(dest),
                        *map(str,paths)], check=True, stdout=subprocess.DEVNULL, timeout=180)
    if not all((dest/p.name).exists() for p in paths):
        raise RuntimeError("Incomplete LibreOffice batch")


def check(rows):
    formulas=[]
    for row in rows:
        assert len(row['books'])==3
        for book in row['books']:
            assert row['formula']==book['formula']
            if row['formula'].startswith('['):
                xl_plan_data._verify(book)
            else:
                formulas.append(book)
    for start in range(0,len(formulas),48):
        group=formulas[start:start+48]
        with tempfile.TemporaryDirectory() as tmp:
            out=Path(tmp)/'converted'
            out.mkdir()
            paths=[]
            for i,book in enumerate(group):
                p=Path(tmp)/f'{i}.xlsx'
                wb=workbook(calc,book,book['formula'])
                wb.save(p)
                wb.close()
                paths.append(p)
            recalculate(paths,out)
            for path,book in zip(paths,group,strict=True):
                result=compare(out/path.name,book)
                require(result==(sum(map(len,book['expected'])),0,0),'Formula verification failed')
    return len(rows)*3
