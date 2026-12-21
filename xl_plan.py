"""Execute 1–4 actions in memory. All source ranges refer to the unmodified workbook."""
import json
from itertools import chain

if __package__:
    from . import actions
else:
    import actions

HELP = """Reply only with 1-4 actions as JSON, e.g.
[["keep","Data!A2:D","B","=","Open"],["group",".","A","sum","D"],["sort",".","B","desc"]]
One action may be a flat array. No formulas or code.
Step 1: "." is target, A2:D ends at last row, use sheet columns. Later steps MUST use "." for previous output, columns restart at A. Prefix + to keep header. Only final result must fit target; unused cells clear.
["drop","A2:D","C","=","Void"] or keep. Tests = != > >= < <= contains starts ends. null is blank.
["unique",".","B","last"] or first
["sort",".","B","asc"] or desc
["copy",".","D","B"] omit columns for all
["join",".","-","A","C"]
["split","B2:B",","]
["part","B2:B","-",2] from 1 or -1 for last
["replace",".","old","new"]
["fill",".",0] blanks
["down","."] or up, trim, upper, lower, title, digits, letters, transpose, stack
["explode",".","C",","]
["append",".","Next!A2:D"]
["lookup","B2:B","Rates!A2:B"]
["group",".","B","sum","D"] or count, min, max"""


def prompt(original: str) -> str:
    """Replace only the formula instructions from prompts.create_prompt."""
    _, start, rest = original.partition("\nTask: ")
    body, end, _ = rest.rpartition(". Formula for ")
    actions._require(start and end and "\nWorkbook preview:\n" in body and "\nTarget: " in body,
                     "prompt")
    return HELP + start + body + ".\nJSON plan:"


def _reference(ref):
    actions._require(type(ref) is str, "reference")
    if ref != ".":
        name, mark, address = ref.rpartition("!")
        if mark:
            actions._require(name and not any(c in name for c in r"[]:/\?*"), "reference")
        actions._require(actions.SOURCE.fullmatch(address.upper()), "reference")


def parse(text):
    """Return one (operation, source, arguments) tuple per step, in execution order."""
    actions._require(type(text) is str and 0 < len(text) <= 4 * 768 + 16)
    try:
        steps = json.loads(text)
    except (ValueError, RecursionError):
        raise ValueError("syntax") from None
    actions._require(type(steps) is list and steps)
    if type(steps[0]) is str:
        steps = [steps]
    actions._require(1 <= len(steps) <= 4)
    parsed = []
    for step in steps:
        actions._require(type(step) is list and all(type(v) in (str, int, float, type(None))
                                                  for v in step))
        op, source, args = actions.parse(json.dumps(step, ensure_ascii=False, separators=(",", ":")))
        raw = source.removeprefix("+")
        if parsed:
            actions._require(raw == ".", "chain")
        _reference(raw)
        if op in ("lookup", "append"):
            _reference(args[0])
        parsed.append((op, source, args))
    return parsed


def _collect(rows, target=None):
    """Bound each result including the padding required for ragged splits."""
    result = []
    width = total = 0
    for row in rows:
        height = len(result) + 1
        width = max(width, len(row))
        if target is not None:
            actions._require(width <= target[0] and height <= target[1], "overflow")
        else:
            actions._require(width <= actions.MAX_COLUMNS and height <= actions.MAX_ROWS
                             and width * height <= actions.MAX_CELLS, "large_intermediate")
        output = []
        for value in row:
            actions._literal(value)
            if isinstance(value, str):
                total += len(value)
                actions._require(total <= actions.MAX_TEXT, "cost")
            output.append(None if actions._empty(value) else value)
        result.append(output)
    if target is None:
        for row in result:
            row.extend([None] * (width - len(row)))
    return result


def _commit(sheet, box, rows):
    """Mirror actions.apply's literal-only write and preflight the whole rectangle."""
    x, y, x2, y2 = box
    pending = []
    for i in range(y, y2 + 1):
        row = rows[i - y] if i - y < len(rows) else []
        for j in range(x, x2 + 1):
            value = row[j - x] if j - x < len(row) else None
            before = sheet._cells.get((i, j))
            actions._require(not isinstance(before, actions.MergedCell), "merged")
            actions._require(before is None or before.data_type != "f", "formula")
            old = before.value if before is not None else None
            if type(old) is not type(value) or old != value:
                pending.append((i, j, value))
    for i, j, value in pending:
        cell = sheet.cell(i, j)
        cell.value = value
        if isinstance(value, str):
            cell.data_type = "s"
    return len(pending)


def apply(wb, table, box, text):
    """Apply a plan to a clean values-only workbook and return the changed cell count."""
    plan = parse(text)
    actions._require(not wb.read_only and not wb.write_only and 1 <= len(wb.worksheets) <= 60,
                     "workbook")
    sheet = wb.worksheets[0] if table is None else next(
        (ws for ws in wb.worksheets if ws.title == table), None)
    actions._require(sheet is not None, "sheet")
    target = actions._bounds(box, "large_target")
    previous = None
    for index, (op, source, args) in enumerate(plan):
        if previous is None:
            rows, left = actions._read(wb, sheet, box, source.removeprefix("+"))
        else:
            rows, left = previous, 1
        header = source.startswith("+")
        data = rows[1:] if header else rows
        actions._require(data, "empty_source")

        def other(ref):
            if previous is not None and ref == ".":
                return previous
            return actions._read(wb, sheet, box, ref)[0]

        transformed = actions._run(op, data, left, args, other)
        previous = _collect(chain(rows[:1] if header else (), transformed),
                            target if index + 1 == len(plan) else None)
    return _commit(sheet, box, previous)
