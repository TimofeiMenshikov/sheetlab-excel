"""Bounded operations on rectangular ranges. No model code is executed."""
import datetime as dt
import json
import math
import random
import re
from collections import Counter
from itertools import chain

from openpyxl import Workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.utils import column_index_from_string, get_column_letter, range_boundaries


HELP = """Reply with one JSON array only. First give the operation, then the source range. "." means target, "A2:D" goes to the last row, "Data!A1:C8" selects a sheet. Prefix + to preserve the header. Use absolute column letters. Results must fit the target. Unused cells are cleared.
["drop","A2:D","C","=","Void"] or keep. Tests = != > >= < <= contains starts ends. Use null for blank.
["unique","A2:D","B","last"] or first
["sort",".","B","asc"] or desc
["copy","A2:E","D","B"] or omit columns for all
["join","A2:C","-","A","C"]
["split","B2:B",","]
["part","B2:B","-",2] field from 1 or -1 for last
["replace",".","old","new"]
["fill",".",0] fills blanks
["down","."] or up, trim, upper, lower, title, digits, letters, transpose, stack (row order)
["explode","A2:D","C",","] split into rows
["append","A2:D","Next!A2:D"]
["lookup","B2:B","Rates!A2:B"]
["group","A2:D","B","sum","D"] or count, min, max"""

MAX_CELLS = 180_000
MAX_ROWS = 100_000
MAX_COLUMNS = 1024
MAX_TEXT = 8_000_000
MAX_STRING = 32767
SOURCE = re.compile(r"([A-Z]{1,3})([1-9][0-9]{0,6})(?::([A-Z]{1,3})([1-9][0-9]{0,6})?)?")
COLUMN = re.compile(r"[A-Z]{1,3}")
BAD_TEXT = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
UNARY = ("trim", "upper", "lower", "title", "digits", "letters")
ARITY = {
    "drop": 3, "keep": 3, "unique": 2, "sort": 2, "split": 1,
    "part": 2, "replace": 2, "fill": 1, "explode": 2, "append": 1,
    "lookup": 1, "group": 3, "transpose": 0, "stack": 0,
    "down": 0, "up": 0, **{op: 0 for op in UNARY},
}


def _require(ok, reason="syntax"):
    if not ok:
        raise ValueError(reason)


def _literal(value):
    if isinstance(value, str):
        _require(len(value) <= MAX_STRING and not BAD_TEXT.search(value), "string")
    elif isinstance(value, float):
        _require(math.isfinite(value), "number")
    elif value is not None:
        _require(isinstance(value, (int, dt.date, dt.time, dt.timedelta)), "type")
    return value


def parse(command):
    """Check the closed syntax before reading any cells. No prose or fences."""
    _require(isinstance(command, str) and 0 < len(command) <= 768)
    try:
        values = json.loads(command)
    except (ValueError, RecursionError):
        raise ValueError("syntax") from None
    _require(type(values) is list and 2 <= len(values) <= 36)
    op, source, *args = values
    _require(type(op) is str and type(source) is str)
    for x in values:
        _require(type(x) in (str, float, int, type(None)))
        if type(x) is str:
            _require(len(x) <= 160 and not (len(x)>1 and x.lstrip().startswith("=")), "string")
        elif type(x) in (float, int):
            _require(abs(x) <= 10**15, "number")
        _literal(x)
    if op == "join":
        _require(len(args) >= 3)
    elif op != "copy":
        _require(ARITY.get(op) == len(args))
    return op, source, args


def _bounds(box, reason):
    _require(isinstance(box, (tuple, list)) and len(box) == 4, reason)
    _require(all(type(x) is int for x in box), reason)
    left, top, right, bottom = box
    _require(1 <= left <= right <= 16384 and 1 <= top <= bottom <= 1048576, reason)
    w, h = right-left+1, bottom-top+1
    _require(w <= MAX_COLUMNS and h <= MAX_ROWS and h*w <= MAX_CELLS, reason)
    return w, h


def _empty(v):
    return v is None or v == ""


def _read(wb, sheet, box, source):
    _require(isinstance(source, str), "reference")
    dynamic = False
    if source == ".":
        region = box
    else:
        raw_name, mark, address = source.rpartition("!")
        if mark:
            name = raw_name.strip("'").replace("''", "'")
            _require(name in wb.sheetnames, "sheet")
            sheet = wb[name]
        m = SOURCE.fullmatch(address.upper())
        _require(m is not None, "reference")
        c1, r1, c2, r2 = m.groups()
        dynamic = bool(c2 and not r2)
        end = int(r2) if r2 else (sheet.max_row if c2 else int(r1))
        region = (column_index_from_string(c1), int(r1), column_index_from_string(c2 or c1), end)
    _bounds(region, "large_input")
    left, top, right, bottom = region
    rows, total = [], 0
    for i in range(top, bottom+1):
        row = []
        for j in range(left, right+1):
            # Avoid allocating openpyxl cells outside the answer on sparse sheets.
            c = sheet._cells.get((i, j))
            _require(c is None or c.data_type != "f", "formula")
            value = None if c is None else _literal(c.value)
            if isinstance(value, str):
                total += len(value)
                _require(total <= MAX_TEXT, "cost")
            row.append(value)
        rows.append(row)
    if dynamic:
        while rows and all(map(_empty, rows[-1])):
            rows.pop()
    _require(rows, "empty_source")
    return rows, left


def _text(x):
    if _empty(x):
        return ""
    if isinstance(x, float) and x.is_integer():
        return str(int(x))
    return str(x)


def _key(x):
    if _empty(x):
        return (3, "")
    if isinstance(x, (int, float)):
        return (0, x)
    if isinstance(x, str):
        return (1, x.casefold())
    return (2, str(x))


def _test(value, condition, operand):
    a, b = _key(value), _key(operand)
    if condition == "=":
        return a == b
    if condition == "!=":
        return a != b
    if condition in (">", ">=", "<", "<="):
        if a[0] != b[0] or _empty(value):
            return False
        return {">": a > b, ">=": a >= b, "<": a < b, "<=": a <= b}[condition]
    _require(condition in ("contains", "starts", "ends") and isinstance(operand, str) and operand)
    x, part = _text(value).casefold(), operand.casefold()
    if condition == "contains":
        return part in x
    return x.startswith(part) if condition == "starts" else x.endswith(part)


def _transform(value, op, args):
    if op == "fill":
        return args[0] if _empty(value) else value
    if _empty(value):
        return None
    s = _text(value)
    if op == "replace":
        old, new = args
        _require(len(s)+(len(new)-len(old))*s.count(old) <= MAX_STRING, "string")
        return s.replace(old, new) if old in s else value
    if op == "trim":
        return " ".join(s.split())
    if op == "upper":
        return s.upper()
    if op == "lower":
        return s.lower()
    if op == "title":
        return s.title()
    if op == "digits":
        return "".join(c for c in s if c.isdigit())
    if op == "letters":
        return "".join(c for c in s if c.isalpha())
    raise ValueError("syntax")


def _run(op, rows, left, args, other):
    """Yield the result, limiting expansion incrementally in apply()."""
    width = len(rows[0])

    def index(letter):
        _require(isinstance(letter, str) and COLUMN.fullmatch(letter), "column")
        idx = column_index_from_string(letter)-left
        _require(0 <= idx < width, "column")
        return idx

    if op in ("keep", "drop"):
        col, cond, val = args
        j = index(col)
        for row in rows:
            if _test(row[j], cond, val) == (op == "keep"):
                yield row
    elif op == "unique":
        j = index(args[0])
        _require(args[1] in ("first", "last"))
        order = range(len(rows)) if args[1] == "first" else reversed(range(len(rows)))
        selected = {}
        for i in order:
            selected.setdefault(_key(rows[i][j]), i)
        for i in sorted(selected.values()):
            yield rows[i]
    elif op == "sort":
        j = index(args[0])
        _require(args[1] in ("asc", "desc"))
        data = (row for row in rows if not _empty(row[j]))
        yield from sorted(data, key=lambda row: _key(row[j]), reverse=args[1] == "desc")
        yield from (row for row in rows if _empty(row[j]))
    elif op == "copy":
        indices = [index(letter) for letter in args] if args else range(width)
        for row in rows:
            yield [row[j] for j in indices]
    elif op == "transpose":
        yield from zip(*rows)
    elif op == "stack":
        for row in rows:
            for v in row:
                yield [v]
    elif op == "join":
        _require(isinstance(args[0], str))
        indices = [index(letter) for letter in args[1:]]
        for row in rows:
            yield [args[0].join(_text(row[j]) for j in indices)]
    elif op in ("split", "part", "explode"):
        j = index(args[0]) if op == "explode" else 0
        delim = args[1] if op == "explode" else args[0]
        _require(isinstance(delim, str) and delim and (op == "explode" or width == 1))
        if op == "part":
            k = args[1]
            _require(type(k) is int and k != 0 and abs(k) <= MAX_COLUMNS)
            k = k-1 if k > 0 else k
        for row in rows:
            fields = _text(row[j]).split(delim)
            if op == "part":
                yield [fields[k] if -len(fields) <= k < len(fields) else None]
            elif op == "split":
                yield fields
            else:
                for part in fields:
                    yield row[:j]+[part]+row[j+1:]
    elif op in ("up", "down"):
        previous = [None]*width
        for row in (rows if op == "down" else reversed(rows)):
            for j, v in enumerate(row):
                if _empty(v):
                    row[j] = previous[j]
                else:
                    previous[j] = v
        yield from rows
    elif op == "append":
        extra = other(args[0])
        _require(len(extra[0]) == width, "width")
        yield from rows
        yield from extra
    elif op == "lookup":
        pairs = other(args[0])
        _require(width == 1 and len(pairs[0]) == 2, "width")
        lookup = {}
        for k, v in pairs:
            if not _empty(k):
                lookup.setdefault(_key(k), v)
        for row in rows:
            yield [lookup.get(_key(row[0]))]
    elif op == "group":
        a, method, b = args
        j, k = index(a), index(b)
        _require(method in ("sum", "count", "min", "max"))
        groups = {}
        for row in rows:
            key = _key(row[j])
            group = groups.setdefault(key, [row[j], []])
            if not _empty(row[k]):
                group[1].append(row[k])
        for key, values in groups.values():
            if method == "count":
                yield [key, len(values)]
            else:
                _require(all(type(v) in (float, int) for v in values), "number")
                f = {"sum": sum, "min": min, "max": max}[method]
                yield [key, f(values) if values else None]
    else:
        _require(op in UNARY+("fill", "replace"))
        if op == "replace":
            _require(all(isinstance(x, str) for x in args) and args[0] and args[0] != args[1])
        if op == "fill":
            _require(not _empty(args[0]))
        for row in rows:
            yield [_transform(v, op, args) for v in row]


def apply(wb, table, box, command):
    """Transform values in place. Never convert literals to formulas or errors."""
    op, source, args = parse(command)
    _require(not wb.read_only and not wb.write_only and 1 <= len(wb.worksheets) <= 60, "workbook")
    table = wb.sheetnames[0] if table is None else table
    _require(table in wb.sheetnames, "sheet")
    sheet = wb[table]
    width, height = _bounds(box, "large_target")
    preserve = source.startswith("+")
    data, left = _read(wb, sheet, box, source[1:] if preserve else source)
    header = [data.pop(0)] if preserve else []
    _require(data, "empty_source")
    other = lambda ref: _read(wb, sheet, box, ref)[0]
    result, total = [], 0
    for row in chain(header, _run(op, data, left, args, other)):
        _require(len(result) < height and len(row) <= width, "overflow")
        output = []
        for v in row:
            _literal(v)
            if isinstance(v, str):
                total += len(v)
                _require(total <= MAX_TEXT, "cost")
            output.append(None if _empty(v) else v)
        result.append(output)
    x, y, x2, y2 = box
    pending = []
    for r in range(height):
        row = result[r] if r < len(result) else []
        for c in range(width):
            new = row[c] if c < len(row) else None
            before = sheet._cells.get((y+r, x+c))
            _require(not isinstance(before, MergedCell), "merged")
            _require(before is None or before.data_type != "f", "formula")
            old = before.value if before else None
            if type(old) is not type(new) or old != new:
                pending.append((y+r, x+c, new))
    for r, c, value in pending:
        cell = sheet.cell(r, c)
        cell.value = value
        if isinstance(value, str):
            cell.data_type = "s"
    return len(pending)


# Independent task generator. No source files, sampled workbook contents,
# interpreter calls, network or Excel calculations are used in this section.
_DOMAINS = (
    ("Invoices", "Supplier", "Arden Beacon Clover Dune Elm Frost", "Office", "London Oslo Lisbon Turin Madrid", "Amount"),
    ("Orders", "Product", "Cable Lamp Chair Table Mouse Screen", "Store", "Kent Hull Leeds York Bath", "Units"),
    ("Returns", "Reason", "Size Damage Quality Defect Delay Other", "Channel", "Online Retail Agency Direct Outlet", "Refund"),
    ("Repairs", "Part", "Fan Motor Frame Valve Gasket Switch", "Depot", "East West North South Center", "Hours"),
    ("Dispatch", "Route", "Dover Reading Exeter Bristol Brighton Doverton", "Carrier", "Wing Sky Eagle Swift Lynx", "Parcels"),
    ("Tickets", "Issue", "Login Access Portal Payment Refund Export", "Team", "Red Blue Gold Green Silver", "Minutes"),
    ("Payroll", "Team", "Legal Sales Research Marketing Finance Support", "Site", "Riga Lima Tokyo Hanoi Milan", "Hours"),
    ("Inventory", "Item", "Washer Bolt Screw Plug Plate Bracket", "Warehouse", "West East Metro Port South", "Stock"),
    ("Bookings", "Event", "Jazz Opera Concert Ballet Cinema Circus", "Venue", "Garden Arena Plaza Dome Square", "Seats"),
    ("Projects", "Lead", "Ortiz Singh Chen Nair Carter Franklin", "Unit", "Alpha Beta Gamma Delta Omega", "Budget"),
    ("Catalog", "Category", "Travel News Art History Fiction Science", "Branch", "Elm Ash Pine Oak Maple", "Copies"),
    ("Shipments", "Port", "Boston Antwerp London Dublin Genoa Hamburg", "Line", "Sea Coast Star Wave Ocean", "Weight"),
)

FAMILIES = (
    "drop", "keep", "remove_blanks", "filter_numbers", "filter_text",
    "unique_first", "unique_last", "sort", "copy", "project", "transpose",
    "stack", "join", "split", "part", "replace", "fill", "down", "up",
    "upper", "lower", "title", "trim", "digits", "letters", "explode",
    "append", "lookup", "group",
)
