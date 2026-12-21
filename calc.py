"""Allowlisted formulas, literal data cells and relative references."""
import re
from pathlib import Path
from openpyxl import Workbook,load_workbook
from openpyxl.formula.tokenizer import Tokenizer
from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries
FUNCS=set("""ABS ACOS AND AGGREGATE ASIN ATAN ATAN2 AVERAGE AVERAGEA AVERAGEIF AVERAGEIFS
CEILING CEILING.MATH CHAR CHOOSE CLEAN CODE COLUMN COLUMNS COMBIN CONCAT CONCATENATE COUNT
COUNTA COUNTBLANK COUNTIF COUNTIFS DATE DATEDIF DATEVALUE DAY DAYS DAYS360 DECIMAL DEGREES
EDATE EOMONTH EVEN EXACT EXP FALSE FIND FIXED FLOOR FLOOR.MATH HLOOKUP HOUR IF IFERROR
IFNA IFS INDEX INT ISBLANK ISERR ISERROR ISEVEN ISLOGICAL ISNA ISNONTEXT ISNUMBER ISODD
ISTEXT LARGE LEFT LEN LN LOG LOG10 LOOKUP LOWER MATCH MAX MAXA MAXIFS MEDIAN MID MIN MINA
MINIFS MINUTE MOD MODE MONTH MROUND N NA NETWORKDAYS NOT NUMBERVALUE ODD OR PERCENTILE
PERCENTRANK PI PMT POWER PRODUCT PROPER QUOTIENT RADIANS RANK RANK.EQ REPLACE REPT RIGHT
ROUND ROUNDDOWN ROUNDUP ROW ROWS SEARCH SECOND SIGN SIN SMALL SQRT STDEV STDEV.S STDEV.P
SUBSTITUTE SUBTOTAL SUM SUMIF SUMIFS SUMPRODUCT SUMSQ SWITCH T TEXT TEXTJOIN TIME TIMEVALUE
TODAY TRANSPOSE TRIM TRUE TRUNC UPPER VALUE VAR VLOOKUP WEEKDAY WEEKDAY WEEKNUM WORKDAY XLOOKUP
XOR YEAR YEARFRAC""".split())
RANGE=re.compile(r"(?:(?:'(?:[^'\[\]#!|\\/:?*\r\n]|'')+'|[\w.]+)!)?(?:\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6}(?::\$?[A-Za-z]{1,3}\$?[1-9]\d{0,6})?|\$?[A-Za-z]{1,3}:\$?[A-Za-z]{1,3}|\$?\d{1,7}:\$?\d{1,7})")
def formula(s,names=None):
    if not 2<=len(s)<=700 or not s.startswith('=') or any(v in s for v in ('\x00','\r','\n','|','\\','[',']','://')):raise ValueError('syntax')
    lex=Tokenizer(s)
    depth=0
    toks=lex.items
    if not toks or len(toks)>220 or lex.render()!=s:raise ValueError('lex')
    for tok in toks:
        t,v,sub=tok.type,tok.value,tok.subtype
        if t in ('FUNC','PAREN'):
            if sub=='OPEN':
                depth+=1
                if t=='FUNC' and v[:-1].upper() not in FUNCS:raise ValueError('function')
            else:depth-=1
            if depth<0 or depth>22:raise ValueError('depth')
        elif t=='OPERAND':
            if sub=='RANGE':
                if not RANGE.fullmatch(v):raise ValueError('reference')
                if '!' in v and names is not None:
                    tab=v.rsplit('!',1)[0].strip("'").replace("''","'")
                    if tab.casefold() not in names:raise ValueError('sheet')
            elif sub=='TEXT':
                if not re.fullmatch(r'"(?:[^"]|"")*"',v):raise ValueError('string')
            elif sub not in ('NUMBER','LOGICAL'):raise ValueError('operand')
        elif t not in ('OPERATOR-INFIX','OPERATOR-PREFIX','OPERATOR-POSTFIX','SEP','WHITE-SPACE'):raise ValueError('token')
    if depth:raise ValueError('unbalanced')
    return s
def extract(text):
    s=text.strip()
    if s.startswith(chr(96)*3) and s.endswith(chr(96)*3):
        s=re.sub(r'^(?:excel|formula|xlsx|text)?\s*','',s[3:-3],flags=re.I).strip()
    if s.startswith(chr(96)) and s.endswith(chr(96)):s=s[1:-1].strip()
    return formula(s)
def literal(c,v):
    c.value=v
    if isinstance(v,str):c.data_type='s'
def fresh(source):
    old=load_workbook(source,read_only=True,data_only=True,keep_links=False)
    wb=Workbook()
    wb.remove(wb.active)
    try:
        if len(old.worksheets)>60:raise ValueError('many_sheets')
        for src in old.worksheets:
            dest=wb.create_sheet(src.title)
            if (src.max_row or 1)*(src.max_column or 1)>1_500_000:raise ValueError('large_input')
            for i,row in enumerate(src.iter_rows(values_only=True),1):
                for j,v in enumerate(row,1):
                    if v is not None:literal(dest.cell(i,j),v)
    finally:old.close()
    return wb
def fill(wb,table,box,f):
    sheet=wb[table]
    x,y,x2,y2=box
    n=(x2-x+1)*(y2-y+1)
    if n>30000:raise ValueError('large_target')
    if n>900 and (re.search(r'\$?[A-Z]{1,3}:\$?[A-Z]{1,3}\b',f) or 'SUMPRODUCT(' in f.upper()):raise ValueError('cost')
    check={name.casefold() for name in wb.sheetnames}
    formula(f,check)
    tr=Translator(f,origin=f'{get_column_letter(x)}{y}')
    for r in range(y,y2+1):
        for c in range(x,x2+1):
            cell=sheet.cell(r,c)
            cell.value=tr.translate_formula(cell.coordinate)
