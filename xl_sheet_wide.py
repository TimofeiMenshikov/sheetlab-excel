"""Synthetic sheet operations with independent target construction."""
import argparse
from collections import Counter
import hashlib
from itertools import combinations
import json
from pathlib import Path
import random

import xl_plan_data as base
from openpyxl.utils import get_column_letter as col

c = base.c
xl_plan = base.xl_plan
SEEDS = (1412202651, 1412202652)
NAMES = ("sheetwide", "sheetwideheld")
# Every block includes exactly 24 examples at each depth. All recipes appear
# once in the first 96, four times in the first 384, and 16 times overall.
RECIPES = (
    ("fill", "down", "up", "trim", "lower", "title", "upper", "letters",
     "digits", "split", "part", "replace", "keep", "drop", "sort", "unique",
     "group", "copy", "join", "transpose", "stack", "append", "explode", "lookup"),
    ("fill group", "fill unique", "fill sort", "down group", "down unique",
     "up group", "up unique", "trim lower", "trim title", "trim upper",
     "trim sort", "lower transpose", "title sort", "letters lower", "letters sort",
     "split title", "part lower", "append sort", "append stack", "explode group",
     "explode sort", "explode unique", "explode join", "lookup upper"),
    ("fill group sort", "fill sort copy", "down group sort", "up group sort",
     "down unique copy", "up unique copy", "fill sort join", "trim lower sort",
     "trim title sort", "trim upper sort", "letters lower sort",
     "letters upper sort", "part lower sort", "split title transpose",
     "trim split transpose", "explode group sort", "explode sort copy",
     "explode unique copy", "explode sort join", "append explode group",
     "explode keep group", "append group sort", "explode unique stack",
     "lookup lower transpose"),
    ("fill keep group sort", "down keep group sort", "up drop group sort",
     "down sort unique copy", "up sort unique copy", "fill sort unique copy",
     "down drop sort copy", "up keep sort join",
     "trim lower sort transpose", "trim title sort transpose",
     "letters lower sort transpose", "trim split title transpose", "trim split lower sort",
     "trim split lower transpose", "append explode group sort",
     "explode keep group sort", "explode drop group sort",
     "explode sort unique copy", "explode keep sort join", "explode unique sort copy",
     "append keep group sort", "append keep sort copy", "explode drop sort copy",
     "letters title sort transpose"),
)
TEXT = {"trim", "letters", "digits", "title", "upper", "lower", "part", "split", "replace", "lookup"}
SPARSE = {"fill", "down", "up"}
# Sheet names, fields, categories and alternate prose are disjoint by split.
SCENES = (
    (("Trips", "Route", "Miles", "Pass"), ("Meals", "Course", "Plates", "Slip"),
     ("Clinic", "Ward", "Visits", "Case"), ("RentalLog", "Desk", "Fees", "File"),
     ("Concerts", "Hall", "Seats", "Stub"), ("Farm", "Crop", "Boxes", "Batch"),
     ("Crews", "Unit", "Hours", "Job"), ("Shops", "Town", "Sales", "Code")),
    (("Camps", "Camp", "Guests", "Tent"), ("Transit", "Stop", "Riders", "Ticket"),
     ("Gallery", "Room", "Prints", "Lot"), ("Garage", "Bay", "Parts", "Order"),
     ("Agency", "Branch", "Calls", "Entry"), ("Docks", "Pier", "Crates", "Load")),
)
WORDS = (
    "Alder Brook Cedar Drift Echo Flint Glen Harbor Iris Lake Moss Pine Ridge Snow Vale Willow".split(),
    "Ash Bloom Cape Dune Frost Gold Haven Jade Lime Oak Pearl Reef Sage Tulip Wood Zinc".split(),
)
DETAILS = (
    "East West Green North Blue Amber Red Sky Rose Clay".split(),
    "Round Oval High Low Giant Quick Soft Long Deep Fair".split(),
)
COMPARE = {
    ">": ("above", "greater than"), ">=": ("at least", "no lower than"),
    "<": ("below", "less than"), "<=": ("at most", "no higher than"),
}
UNARY = {
    "trim": ("Strip outer spaces and collapse repeated spaces",
             "Remove padding and leave one space between words"),
    "upper": ("Make all letters uppercase", "Convert the text to capitals"),
    "lower": ("Make all letters lowercase", "Use small letters throughout"),
    "title": ("Capitalize each word and lowercase the rest",
              "Use title case for every word"),
    "letters": ("Keep only letters in their original case",
                "Discard all nonletters without changing case"),
    "digits": ("Keep just the digits as text", "Extract all numerals as a text string"),
    "stack": ("Read rows left to right into one column", "List cells in row order vertically"),
    "transpose": ("Transpose the result", "Turn each row into a column"),
    "down": ("Fill gaps from the nearest value above", "Carry the preceding value down through blanks"),
    "up": ("Fill gaps from the nearest value below", "Use the next nonempty entry for each blank above it"),
}


def require(ok, message):
    if not ok:
        raise ValueError(message)


def _spec(recipe, rng, held):
    ops = recipe.split()
    tab, key, value, code = rng.choice(SCENES[held])
    names = dict(k=key, v=value, r=code, z=("Label", "Caption")[held])
    text = ops[0] in TEXT
    # In a lookup the visible key, not its mapped value, is in the input.
    if "lookup" in ops:
        names["z"] = key
    fields = ["z"] if text else rng.sample(["k", "v", "r"], 3)
    x = rng.randint(1, 4)
    n = rng.randint(5, 7)
    y = rng.randint(2, 9 - n)  # all primary source rows are visible in the preview
    desc = rng.choice([True, False])
    method = rng.choice(["sum", "min", "max", "count"])
    order = rng.choice(["first", "last"])
    op = rng.choice(tuple(COMPARE))
    threshold = rng.randint(31, 68)
    separator = rng.choice(["-", "/", "_"]) if text else rng.choice([",", "/", "+"])
    filler = rng.choice((("Other", "Pending", "NoneYet"), ("Unknown", "Missing", "Open"))[held])
    newsep = rng.choice([":", ".", "+"])
    joiner = rng.choice([":", "/", "-"])
    index = rng.choice([1, 2, -1])
    # Projection must not be reproducible by reading a narrower contiguous range.
    pairs = [p for a in ("r", "v") for p in (["k", a], [a, "k"])
             if fields.index(p[1]) != fields.index(p[0]) + 1] if not text else []
    project = rng.choice(pairs) if pairs else []
    group_sort = rng.choice(["k", "v"]) if method != "count" else "k"
    header_ok = set(ops) <= (SPARSE | {"keep", "drop", "unique", "sort"})
    header = header_ok and rng.randrange(4) == 0
    inplace = (header_ok or (len(ops) == 1 and ops[0] in TEXT - {"split", "lookup"}))
    inplace = inplace and rng.randrange(3) == 0
    other = ("Later", "More")[held] if "append" in ops else ("Map", "Labels")[held]
    target = tab if inplace or rng.randrange(2) else ("Clean", "Final")[held]
    tx = x if inplace else (x + len(fields) + rng.randint(1, 2) if target == tab else rng.randint(1, 4))
    ty = y - header if inplace else rng.randint(1, 4)
    return dict(ops=ops, text=text, held=held, tab=tab, names=names, fields=fields,
                x=x, y=y, n=n, method=method, desc=desc, order=order, op=op,
                threshold=threshold, sep=separator, filler=filler, newsep=newsep, joiner=joiner,
                index=index, project=project, group_sort=group_sort, header=header,
                inplace=inplace, other=other, target=target, tx=tx, ty=ty, style=rng.randrange(3))


def _render(s):
    """Compile the task description and bounded plan from named fields."""
    ops, held, fields = s["ops"], s["held"], s["fields"][:]
    tab, names, n = s["tab"], s["names"], s["n"]
    x, y = s["x"], s["y"]
    start, top = y - s["header"], "+" if s["header"] else ""
    src = tab + "!" + base._range(x, start, len(fields), n + s["header"])
    label = names["z"] + " column" if s["text"] else ("table", "records")[held]
    last = y + n - 1
    openings = ((f"Use the {label} in {tab}, rows {y}-{last}",
                 f"Read the {label} on {tab} from row {y} through {last}",
                 f"Work with the {label} in rows {y}-{last} on {tab}"),
                (f"On {tab} take rows {y} to {last} of the {label}",
                 f"My {label} on {tab} start at row {y} and end at {last}" if not s["text"] else
                 f"The {label} on {tab} runs from row {y} to row {last}",
                 f"Start with {tab}. Use rows {y} to {last} of the {label}"))
    text = [openings[held][s["style"]]]
    if "trim" in ops:
        # prompts.field compresses whitespace in previews, never in the workbook.
        text.append(("The preview hides extra spaces", "Padding may be invisible here")[held])
    aggregate = {"sum": "total", "count": "row count", "min": "minimum", "max": "maximum"}[s["method"]]
    amount = aggregate if s["method"] == "count" else aggregate + " " + names["v"]
    steps = []
    for i, op in enumerate(ops):
        pos = {k: col((1 if i else x) + j) for j, k in enumerate(fields)}
        step = [op, top + ("." if i else src)]
        if op in UNARY:
            words = UNARY[op][held]
        elif op == "fill":
            step.append(s["filler"])
            words = ("Fill blanks with ", "Replace missing entries with ")[held] + repr(s["filler"])
        elif op in ("keep", "drop"):
            step.extend([pos["v"], s["op"], s["threshold"]])
            verb = {"keep": ("Keep", "Retain"), "drop": ("Remove", "Exclude")}[op][held]
            words = f"{verb} rows with {names['v']} {COMPARE[s['op']][held]} {s['threshold']}"
        elif op == "unique":
            step.extend([pos["k"], s["order"]])
            key, which = names["k"], s["order"]
            words = (f"Keep the {which} row per {key} in current order",
                     f"For each {key} take its {which} record without reordering")[held]
        elif op == "group":
            step.extend([pos["k"], s["method"], pos["v"]])
            fields = ["k", "v"]
            words = (f"List each {names['k']} and its {amount}",
                     f"Group by {names['k']} and show the key then {amount}")[held]
            words += " in order of first appearance"
        elif op == "sort":
            field = "z" if s["text"] else s["group_sort"] if "group" in ops else "v"
            step.extend([pos[field], "desc" if s["desc"] else "asc"])
            if s["text"]:
                key = "the first field" if "split" in ops else "the resulting values"
            else:
                key = amount if "group" in ops and field == "v" else names[field]
            words = ("Sort by ", "Order by ")[held] + key + (" descending" if s["desc"] else " ascending")
            if "explode" in ops or "group" in ops:
                words += ", keeping ties in order"
        elif op == "copy":
            fields = s["project"][:]
            step.extend(pos[k] for k in fields)
            words = ("Keep only columns ", "Return just the fields ")[held] + names[fields[0]] + " then " + names[fields[1]]
        elif op == "join":
            step.extend([s["joiner"], pos["k"], pos["r"]])
            words = ("Join ", "Combine ")[held] + f"{names['k']} and {names['r']} with '{s['joiner']}' in one column"
        elif op == "lookup":
            step.append(s["other"] + "!" + base._range(1, 2, 2, n))
            words = (f"Look up the {('Label', 'Caption')[held]} in {s['other']}. Return labels only",
                     f"Replace each key with its exact matching Caption from {s['other']}")[held]
        elif op == "append":
            step.append(s["other"] + "!" + base._range(x, y, len(fields), 2))
            words = (f"Append both data rows from {s['other']}",
                     f"Add the two entries from {s['other']} at the bottom")[held]
        elif op == "explode":
            step.extend([pos["k"], s["sep"]])
            words = (f"Split {names['k']} on '{s['sep']}' into rows, repeating other fields",
                     f"Make one row per '{s['sep']}'-separated {names['k']} in order, copying the other values")[held]
        elif op in ("split", "part", "replace"):
            step.append(s["sep"])
            if op == "split":
                words = ("Split into two columns on ", "Separate the fields at ")[held] + repr(s["sep"])
                fields = ["z", "z2"]
            elif op == "part":
                step.append(s["index"])
                field = {1: "first", 2: "second", -1: "last"}[s["index"]]
                words = (f"Keep the {field} field separated by '{s['sep']}'",
                         f"Return the {field} part using '{s['sep']}' as delimiter")[held]
            else:
                step.append(s["newsep"])
                words = ("Replace ", "Substitute ")[held] + f"'{s['sep']}' with '{s['newsep']}'"
        else:
            raise ValueError(op)
        steps.append(step)
        text.append(words)
    text.append(("Include the header unchanged" if s["header"] else "No header") if not held else
                ("Preserve the heading row" if s["header"] else "Omit headings"))
    return ". ".join(text) + ".", json.dumps(steps, separators=(",", ":"), allow_nan=False)


def _grid(s, rows):
    fields = s["fields"]
    margin = s["x"] - 1
    headers = [s["names"][k] for k in fields]
    return ([[None] * (margin + len(fields)) for _ in range(s["y"] - 2)] +
            [[None]*margin + headers] + [[None]*margin + [r[k] for k in fields] for r in rows])


def _end(ops, result):
    if ops[-1] == "transpose":
        return [list(row) for row in zip(*result)]
    if ops[-1] == "stack":
        return [[value] for row in result for value in row]
    return result


def _text_book(s, rng):
    """Derive clean values before injecting padding, punctuation or noise."""
    ops, n, held = s["ops"], s["n"], s["held"]
    left = rng.sample(WORDS[held], n)
    right = rng.sample(DETAILS[held], n)
    numbers = rng.sample(range(10, 99), n)
    result, source, mapping = [], [], []
    for a, b, d in zip(left, right, numbers):
        # Both capital and lowercase letters ensure changing case has an effect.
        first, second = a[0].lower() + a[1:].upper(), b[0].lower() + b[1:].upper()
        if "lookup" in ops:
            raw = a
            mapping.append([a, second])
            values = [second]
        elif "letters" in ops or "digits" in ops:
            raw = first + s["sep"] + str(d) + second
            values = [first + second] if "letters" in ops else [str(d)]
        elif "replace" in ops:
            raw = first + s["sep"] + str(d)
            values = [first + s["newsep"] + str(d)]
        elif "part" in ops:
            # Three fields let the user distinguish positions 2 and -1.
            raw = s["sep"].join([first, second, first[:2] + second[-2:]])
            values = [{1: first, 2: second, -1: first[:2] + second[-2:]}[s["index"]]]
        elif "split" in ops:
            raw = first + s["sep"] + second
            values = [first, second]
        else:
            values = [first + " " + second]
            raw = first + ("   " if "trim" in ops else " ") + second
        if "trim" in ops:
            raw = " " * rng.randint(1, 3) + raw + " " * rng.randint(1, 3)
        source.append(dict(z=raw))
        if "title" in ops:
            values = [" ".join(w.capitalize() for w in word.split(" ")) for word in values]
        elif "upper" in ops:
            values = [w.upper() for w in values]
        elif "lower" in ops:
            values = [w.lower() for w in values]
        result.append(values)
    if "sort" in ops:
        result.sort(key=lambda r: r[0].casefold(), reverse=s["desc"])
    sheets = {s["tab"]: _grid(s, source)}
    if mapping:
        rng.shuffle(mapping)
        names = [s["names"]["k"], ("Label", "Caption")[held]]
        sheets[s["other"]] = [names] + mapping
    return sheets, _end(ops, result)


def _pattern(s, rng):
    """Plan a constant answer shape without sharing values across books."""
    ops, n = s["ops"], s["n"]
    groups = [[i % 3] for i in range(n)]
    rng.shuffle(groups)
    if "append" in ops:
        groups += [[3], [0]]
    if "explode" in ops:
        # Splits retain source order. The order of pieces matters at tied quantities.
        for i in range(0, len(groups), 2):
            groups[i].append((groups[i][0] + rng.choice([1, 2])) % 3)
    gaps = []
    if ops[0] in SPARSE:
        width = rng.choice([1, 2])
        start = rng.randint(1, n - width - 1)
        gaps = list(range(start, start + width))
        # Values at each end of a run differ, distinguishing upward and
        # downward fills. The hidden logical group, not a scan of cells,
        # determines the ground truth for every missing entry.
        left, right = groups[start-1][0], groups[start+width][0]
        if left == right:
            right = (left + 1) % 3
            groups[start+width] = [right]
        replacement = {"fill": 4, "up": right, "down": left}[ops[0]]
        for i in gaps:
            groups[i] = [replacement]
    omit = set()
    if "keep" in ops or "drop" in ops:
        choices = [i for i in range(n) if i not in gaps]
        omit = set(rng.sample(choices, 2))
    return groups, gaps, omit


def _records(s, pattern, rng):
    groups, gaps, omit = pattern
    n = len(groups)
    labels = rng.sample(WORDS[s["held"]], 4) + [s["filler"]]
    codes = rng.sample(range(101, 999), n)
    low = rng.sample(range(10, 30), n)
    high = rng.sample(range(70, 99), n)
    boundary = False
    source, records = [], []
    for i, group in enumerate(groups):
        # Encode a preselected inclusion flag as a numerical comparison.
        # The solver below never needs to evaluate that comparison.
        included = i not in omit
        if omit:
            match = included if "keep" in s["ops"] else not included
            if not boundary and match == ("=" in s["op"]):
                amount, boundary = s["threshold"], True
            else:
                amount = high[i] if match == s["op"].startswith(">") else low[i]
        else:
            amount = rng.choice([low[i], high[i]])
        code = ("T" if s["held"] else "R") + str(codes[i])
        values = [labels[g] for g in group]
        source.append(dict(k=None if i in gaps else s["sep"].join(values), v=amount, r=code))
        if included:
            records.extend(dict(k=key, v=amount, r=code) for key in values)
    return source, records


def _record_answer(s, records):
    """Independent relational solution using semantic field names only."""
    ops = s["ops"]
    if "group" in ops:
        buckets = {}
        for record in records:
            buckets.setdefault(record["k"], []).append(record["v"])
        agg = {"min": min, "max": max, "sum": sum, "count": len}[s["method"]]
        table = [[key, agg(numbers)] for key, numbers in buckets.items()]
        if "sort" in ops:
            col_idx = int(s["group_sort"] == "v")
            table.sort(key=lambda pair: pair[col_idx], reverse=s["desc"])
        return _end(ops, table)
    if "sort" in ops and ("unique" not in ops or ops.index("sort") < ops.index("unique")):
        records = sorted(records, key=lambda r: r["v"], reverse=s["desc"])
    if "unique" in ops:
        keep = {}
        for i, record in enumerate(records):
            if s["order"] == "last" or record["k"] not in keep:
                keep[record["k"]] = i
        records = [records[i] for i in sorted(keep.values())]
        if "sort" in ops and ops.index("sort") > ops.index("unique"):
            records.sort(key=lambda r: r["v"], reverse=s["desc"])
    if "join" in ops:
        return [[r["k"] + s["joiner"] + r["r"]] for r in records]
    fields = s["project"] if "copy" in ops else s["fields"]
    table = [[r[f] for f in fields] for r in records]
    if s["header"]:
        table.insert(0, [s["names"][f] for f in fields])
    return _end(ops, table)


def _record_book(s, pattern, rng):
    source, records = _records(s, pattern, rng)
    expected = _record_answer(s, records)
    sheets = {s["tab"]: _grid(s, source[:s["n"]])}
    if "append" in s["ops"]:
        sheets[s["other"]] = _grid(s, source[s["n"]:])
    return sheets, expected


def _book(s, pattern, instruction, command, rng):
    sheets, expected = _text_book(s, rng) if s["text"] else _record_book(s, pattern, rng)
    x, y, tab = s["tx"], s["ty"], s["target"]
    w = len(expected[0])
    if s["inplace"]:
        # For shrinking in-place operations the surplus cells must be blank.
        expected.extend([[None] * w for _ in range(s["n"] + s["header"] - len(expected))])
    h = len(expected)
    target = sheets.setdefault(tab, [])
    target.extend([] for _ in range(y+h-1-len(target)))
    for row in target:
        row.extend([None] * (x+w-1-len(row)))
    return dict(sheets=sheets, answer_position=tab + "!" + base._range(x, y, w, h),
                instruction=instruction, expected=expected, formula=command, family="_".join(s["ops"]))


def _episode(recipe, held, rng, seen):
    for attempt in range(512):
        s = _spec(recipe, rng, held)
        instruction, command = _render(s)
        if command in seen["plans"] or len(command.encode("ascii")) > 152:
            continue
        pattern = _pattern(s, rng) if not s["text"] else None
        books = [_book(s, pattern, instruction, command, rng) for _ in range(3)]
        require(len({b["answer_position"] for b in books}) == 1, "inconsistent target")
        if len({c.sha(b["expected"]) for b in books}) != 3:
            continue
        keys = {c.sha(b["sheets"]) for b in books}
        if len(keys) != 3 or keys & seen["inputs"]:
            continue
        first = books[0]
        prompt = xl_plan.prompt(c.create_prompt(instruction, first["sheets"], first["answer_position"]))
        uid = c.sha(prompt)[:20]
        if len(prompt) > 1760 or uid in seen["ids"]:
            continue
        row = dict(id=uid, prompt=prompt, family=first["family"], formula=command, books=books)
        # A wrong oracle or invalid full plan is a hard failure. Every deletion
        # must spoil the result on EACH workbook, even when removing step one
        # and substituting the original source for the new leading dot.
        if min(base._verify(b) for b in books) <= 0:
            continue
        try:
            for book in books:
                base._check_deletions(dict(row, books=[book]))
        except AssertionError as exc:
            if not exc.args or exc.args[0][0] != "redundant step":
                raise
            continue
        seen["inputs"].update(keys)
        seen["plans"].add(command)
        seen["ids"].add(uid)
        return row
    raise RuntimeError("exhausted candidates for " + recipe)


def generate(held=False):
    """Return checked rows. No file reads, model or global random state."""
    rng = random.Random(SEEDS[held])
    seen = dict(inputs=set(), plans=set(), ids=set())
    rows = []
    for _ in range(1 if held else 16):
        for cycle in zip(*(rng.sample(group, len(group)) for group in RECIPES)):
            rows.extend(_episode(recipe, held, rng, seen) for recipe in cycle)
    return rows
