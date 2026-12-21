"""Synthetic workbook plans. No files or benchmark episodes are read or written.

generate() returns 384 training episodes. generate(True) uses different names,
vocabulary, phrasing and seeds to test the same repertoire on 64 new problems.
The reference answers use logical records, not cell references or the interpreter.
Running this module also cross-checks the executor on all three books per plan.
"""
from collections import Counter
import json
import random

from openpyxl import Workbook
from openpyxl.utils import get_column_letter as col, range_boundaries

import xl_cases as c
import xl_plan


# Each run of 48 tasks includes one of every recipe. No recipe is specific
# to a domain, a column layout, a sheet count or a particular sort direction.
RECIPES = (
    ("keep", "drop", "sort", "unique", "copy", "group", "join", "split",
     "part", "replace", "digits", "transpose", "lookup", "append", "upper", "stack"),
    ("keep sort", "drop copy", "keep group", "group sort",
     "sort unique", "unique copy", "unique sort", "sort copy",
     "join upper", "split sort", "keep join", "copy transpose",
     "digits sort", "part sort", "append group", "drop unique"),
    ("keep group sort", "drop group sort", "keep sort copy", "drop sort join",
     "keep unique copy", "keep sort unique", "sort unique copy", "sort unique sort",
     "keep copy transpose", "keep join upper", "join upper sort", "sort copy transpose",
     "split sort copy", "append keep group", "append unique sort", "append sort copy"),
)
DOMAINS = (
    (("Orders", "Item", "Lamp Cable Chair Mat Pen Bag", "Units", "Cost"),
     ("Log", "Site", "Lima Oslo Bath Riga Bonn York", "Hours", "Fee"),
     ("Shows", "Venue", "Park Mill Hall Tower Dock Arena", "Seats", "Sales"),
     ("Tickets", "Team", "Red Grey Gold Blue Pink Lime", "Minutes", "Cost"),
     ("Stock", "Store", "Nova Alps City Metro Hill Lake", "Boxes", "Value"),
     ("Work", "Dept", "Sales Design Tech QA HR Ops", "Days", "Pay")),
    (("Freight", "Port", "Dover Turin Oslo Hull Perth Genoa", "Crates", "Price"),
     ("Library", "Genre", "Art Music News Travel Math Drama", "Copies", "Price"),
     ("Visits", "Guide", "Chen Singh Arno Beck Reed Jones", "Guests", "Tip"),
     ("Rental", "Gear", "Boat Bike Board Skis Canoe Van", "Weeks", "Rent")),
)
STATES = (("Open", "Closed", "Held"), ("Ready", "Review", "Pending"),
          ("Due", "Late", "Paid"), ("New", "Active", "Done"))
COMPARISONS = {
    ">": ("above", "greater than"), ">=": ("at least", "no less than"),
    "<": ("below", "less than"), "<=": ("at most", "no more than"),
}
AGGREGATES = {"sum": sum, "min": min, "max": max, "count": len}
AGG_NAMES = {"sum": "total", "min": "minimum", "max": "maximum", "count": "count of"}
SINGLE = {"split", "part", "digits", "replace", "upper", "lookup"}
FULL = {"keep", "drop", "sort", "unique"}


def _range(x, y, w, h=None):
    a = col(x) + str(y)
    if w == h == 1:
        return a
    return a + ":" + col(x + w - 1) + (str(y + h - 1) if h else "")


def _spec(rng, ops, held):
    tab, key, words, measure, second = rng.choice(DOMAINS[held])
    names = dict(g=key, s=("Status", "Stage")[held], n=measure,
                 v=second, r=rng.choice(("Code", "Ref", "ID")))
    fields = list("gsnr" + rng.choice(("", "v")))
    rng.shuffle(fields)
    x, y = rng.choice((1, 1, 2, 3)), rng.choice((2, 2, 3))
    n = rng.randint(6, 10)
    main = rng.choice([f for f in fields if f in "nv"])
    condition = rng.choice(("s", "n", "n"))
    states = rng.choice(STATES[2 * held:2 * held + 2])
    op = rng.choice(tuple(COMPARISONS)) if condition == "n" else "="
    threshold = rng.randint(15, 80) if condition == "n" else rng.choice(states)
    # After splitting, the only two fields are category and reference suffix.
    project = (["r", "g"] if ops[0] == "split" else
               rng.sample(fields, rng.choice((1, 2, 2, 3))))
    group = rng.choice(("sum", "min", "max", "count"))
    if "group" in ops and ("keep" in ops or "drop" in ops) and condition == main:
        # A lower bound leaves a maximum intact (likewise upper bound/minimum).
        # With positive values a sum must change when discarding records.
        if group in ("min", "max"):
            group = "sum"
    order = rng.choice(("first", "last"))
    desc = rng.choice((True, False))
    by = rng.choice(("g", main)) if "group" in ops and group != "count" else "g"
    sep = rng.choice(("-", "/", "_"))
    header = set(ops) <= FULL and rng.random() < 0.3
    inline = (set(ops) <= FULL or ops in (["upper"], ["replace"], ["digits"])) and rng.random() < 0.5
    target = tab if inline or rng.random() < 0.55 else ("Output", "Report")[held]
    other = ("Next", "Extra")[held] if "append" in ops else ("Rates", "Values")[held]
    # Generate the plan from physical coordinates and the instruction from field
    # names. Only _answer() accesses logical input records to calculate answers.
    first = ("g" if ops[0] in ("upper", "lookup") else "r") if ops[0] in SINGLE else None
    cols = [first] if first else fields
    left = x + fields.index(first) if first else x
    top = y - int(header)
    source = tab + "!" + _range(left, top, len(cols))
    steps = []
    prose = []
    join_fields = rng.sample(["r", "g", "s"], 2)
    if "upper" in ops and "join" in ops and "r" in join_fields:
        # Keep a mixed-case field so upper changes every such output.
        join_fields = ["s", "g"]
        rng.shuffle(join_fields)
    join_sep = rng.choice((":", "-", " "))
    part = rng.choice((1, 2))
    suffix = rng.choice((":", ".", "+"))
    sort_key = rng.choice(("r", main))
    if ops.count("sort") == 2:
        # Codes begin with the category. Sorting on them would make the
        # second sort, by category, redundant after deduplication.
        sort_key = main
    for j, action in enumerate(ops):
        pos = {k: col((left if j == 0 else 1) + i) for i, k in enumerate(cols)}
        step = [action, ("+" if header else "") + ("." if j else source)]
        if action in ("keep", "drop"):
            step.extend([pos[condition], op, threshold])
            verb = {"keep": ("Keep", "Retain"), "drop": ("Remove", "Exclude")}[action][held]
            test = "equal to" if op == "=" else COMPARISONS[op][held]
            text = f"{verb} rows with {names[condition]} {test} {threshold}"
        elif action == "group":
            step.extend([pos["g"], group, pos[main]])
            cols = ["g", main]
            agg = AGG_NAMES[group] + " " + names[main]
            text = (f"Show each {key} with its {agg}", f"For each {key}, return the {key} and {agg}")[held]
            if j == len(ops) - 1:
                text += " in order of first appearance"
        elif action == "unique":
            step.extend([pos["g"], order])
            text = (f"Keep the {order} row per {key}", f"Take just the {order} record for each {key}")[held]
            text += " without reordering"
        elif action == "sort":
            if "group" in ops:
                k = by
                label = key if k == "g" else f"{AGG_NAMES[group]} {names[main]}"
            elif len(cols) == 1:
                k, label = cols[0], "the result"
            elif j > 0 and ops[j - 1] == "split":
                k, label = "r", "the second field"
            else:
                k = "g" if j == 2 and ops[0] == "sort" else sort_key
                label = names[k]
            step.extend([pos[k], "desc" if desc else "asc"])
            text = ("Sort by ", "Order by ")[held] + label + (" descending" if desc else " ascending")
        elif action == "copy":
            step.extend(pos[f] for f in project)
            cols = project
            if ops[0] == "split":
                text = "Swap the two fields"
            else:
                text = ("Return only ", "Show just ")[held] + ", ".join(names[f] for f in project)
                if len(project) > 1:
                    text += " in that order"
        elif action == "join":
            a, b = join_fields
            step.extend([join_sep, pos[a], pos[b]])
            cols = ["text"]
            delim = "a space" if join_sep == " " else f"'{join_sep}'"
            text = ("Join ", "Combine ")[held] + f"{names[a]} and {names[b]} with {delim} in one column"
        elif action == "append":
            step.append(other + "!" + _range(x, y, len(fields)))
            text = (f"Append the data from {other}", f"Add all rows from {other} at the bottom")[held]
        elif action == "lookup":
            step.append(other + "!A2:B")
            text = f"Look up the rate in {other} for each {key} in source order. Return rates only"
        elif action in ("split", "part", "replace", "digits"):
            if action == "split":
                step.append(sep)
                cols = ["g", "r"]
                text = f"Split {names['r']} on '{sep}' into two columns"
            elif action == "part":
                step.extend([sep, part])
                which = "first" if part == 1 else "second"
                text = f"Extract the {which} field of {names['r']} delimited by '{sep}' as text"
            elif action == "replace":
                step.extend([sep, suffix])
                text = f"In {names['r']}, replace each '{sep}' with '{suffix}'"
            else:
                text = f"Extract only digits from {names['r']} as text"
        elif action == "upper":
            text = "Convert " + (key if not j else "the result") + " to uppercase"
        elif action == "transpose":
            text = "Transpose the table so each row becomes a column"
        elif action == "stack":
            text = "Stack the cells in a single column, reading each row from left to right"
        else:
            raise ValueError(action)
        steps.append(step)
        prose.append(text)
    intro = (f"Use {tab} from row {y}. ", f"Start with {tab}. Data begins on row {y}. ")[held]
    ending = " Include the original header." if header else " No headers in the output."
    desc_text = intro + ". ".join(prose) + "." + ending
    command = json.dumps(steps, separators=(",", ":"), allow_nan=False)
    tx = left if inline else (x + len(fields) + rng.randint(1, 3) if target == tab else rng.randint(1, 4))
    ty = top if inline else rng.randint(1, 4)
    return dict(tab=tab, fields=fields, names=names, x=x, y=y, n=n, ops=ops, words=words.split(),
                states=states, condition=condition, op=op, threshold=threshold, main=main, by=by,
                group=group, project=project, order=order, desc=desc, sort_key=sort_key,
                sep=sep, part=part, suffix=suffix, join_fields=join_fields, join_sep=join_sep,
                other=other, header=header, inline=inline, target=target, tx=tx, ty=ty,
                instruction=desc_text, formula=command)


def _records(s, rng, version):
    """Data with known boundary cases and a stable output shape across books."""
    ops = s["ops"]
    extra = 3 if "append" in ops else 0
    n = s["n"]
    if "group" in ops or "unique" in ops:
        n += version
    wanted = s["n"] - 2
    # Each category survives filtering. One appears twice, so collapsing by
    # category after filtering is a meaningful operation.
    categories = rng.sample(s["words"], 4)
    included = (categories[:3] + rng.choices(categories[:3], k=wanted - 3))
    excluded = rng.choices(categories[:3], k=n - wanted)
    flags = [(k, True) for k in included] + [(k, False) for k in excluded]
    rng.shuffle(flags)
    if extra:
        extra_rows = [(categories[3], True), (categories[3], False), (categories[0], True)]
        rng.shuffle(extra_rows)
        flags.extend(extra_rows)
    codes = rng.sample(range(100, 999), len(flags))
    extra_values = rng.sample(range(20, 350), len(flags))
    smaller = list(range(1, 15))
    larger = list(range(81, 200))
    rng.shuffle(smaller)
    rng.shuffle(larger)
    states = s["states"]
    op, t = s["op"], s["threshold"]
    boundary_used = False
    rows = []
    for i, (k, eligible) in enumerate(flags):
        # Preassigned flags, not a parsed predicate, decide the oracle subset.
        match = eligible if "drop" not in ops else not eligible
        if s["condition"] == "s":
            status = t if match else rng.choice([e for e in states if e != t])
            num = larger.pop()
        else:
            status = rng.choice(states)
            if not boundary_used and match == ("=" in op):
                num, boundary_used = t, True
            else:
                num = larger.pop() if match == (op[0] == ">") else smaller.pop()
        digits = str(codes[i])
        rows.append(dict(g=k, s=status, n=num, v=extra_values[i], r=k + s["sep"] + digits,
                         digits=digits, eligible=eligible))
    rates = dict(zip(categories, rng.sample(range(5, 95), 4)))
    return rows, rates, n


def _answer(s, rows, rates):
    """Solve from named fields. No generated plan, workbook or DSL as input."""
    ops, fields = s["ops"], s["fields"]
    if "keep" in ops or "drop" in ops:
        rows = [r for r in rows if r["eligible"]]
    if "group" in ops:
        buckets = {}
        for r in rows:
            buckets.setdefault(r["g"], []).append(r[s["main"]])
        agg = AGGREGATES[s["group"]]
        table = [[k, agg(v)] for k, v in buckets.items()]
        if "sort" in ops:
            j = int(s["by"] != "g")
            table.sort(key=lambda pair: pair[j], reverse=s["desc"])
        return table
    if "lookup" in ops:
        return [[rates[r["g"]]] for r in rows]
    if ops[0] == "split":
        pairs = [[r["g"], r["digits"]] for r in rows]
        if "sort" in ops:
            pairs.sort(key=lambda pair: pair[1], reverse=s["desc"])
        return [p[::-1] for p in pairs] if "copy" in ops else pairs
    if ops[0] in ("digits", "part", "replace", "upper"):
        single = []
        for r in rows:
            if ops[0] == "replace":
                single.append(r["g"] + s["suffix"] + r["digits"])
            elif ops[0] == "upper":
                single.append(r["g"].upper())
            elif ops[0] == "part" and s["part"] == 1:
                single.append(r["g"])
            else:
                single.append(r["digits"])
        if "sort" in ops:
            single.sort(reverse=s["desc"])
        return [[v] for v in single]

    if "sort" in ops and "join" not in ops[:1] and (
            "unique" not in ops or ops.index("sort") < ops.index("unique")):
        rows = sorted(rows, key=lambda r: r[s["sort_key"]], reverse=s["desc"])
    if "unique" in ops:
        which = 0 if s["order"] == "first" else -1
        chosen = {key: [r for r in rows if r["g"] == key][which] for key in {r["g"] for r in rows}}
        rows = [r for r in rows if chosen[r["g"]] is r]
        if ops[-1] == "sort":
            key = "g" if ops[0] == "sort" else s["sort_key"]
            rows.sort(key=lambda r: r[key], reverse=s["desc"])
    if "join" in ops:
        a, b = s["join_fields"]
        values = [r[a] + s["join_sep"] + r[b] for r in rows]
        if "upper" in ops:
            values = [v.upper() for v in values]
        if ops[-1] == "sort":
            values.sort(key=str.casefold, reverse=s["desc"])
        return [[v] for v in values]
    if "copy" in ops:
        fields = s["project"]
    table = [[r[k] for k in fields] for r in rows]
    if "transpose" in ops:
        return [list(row) for row in zip(*table)]
    if "stack" in ops:
        return [[v] for row in table for v in row]
    if s["header"]:
        table.insert(0, [s["names"][k] for k in fields])
    return table


def _grid(s, rows):
    fields = s["fields"]
    table = [[s["names"][k] for k in fields]] + [[r[k] for k in fields] for r in rows]
    margin = s["x"] - 1
    return ([[None] * (len(fields) + margin) for _ in range(s["y"] - 2)] +
            [[None] * margin + r for r in table])


def _book(s, rng, version):
    rows, rates, n = _records(s, rng, version)
    expected = _answer(s, rows, rates)
    sheets = {s["tab"]: _grid(s, rows[:n])}
    if "append" in s["ops"]:
        sheets[s["other"]] = _grid(s, rows[n:])
    if "lookup" in s["ops"]:
        pairs = [[k, v] for k, v in rates.items()]
        rng.shuffle(pairs)
        sheets[s["other"]] = [[s["names"]["g"], "Rate"]] + pairs
    tx, ty, target = s["tx"], s["ty"], s["target"]
    # In-place filtering removes the surplus source rows. Use a fixed region
    # in all three versions; the tallest instance may have two extra records.
    w, h = len(expected[0]), len(expected)
    if s["inline"] and ("unique" in s["ops"] or "keep" in s["ops"] or "drop" in s["ops"]):
        h = s["n"] + 2 * ("unique" in s["ops"]) + int(s["header"])
        expected += [[None] * w for _ in range(h - len(expected))]
    grid = sheets.setdefault(target, [])
    width = max(tx + w - 1, len(grid[0]) if grid else 0)
    grid.extend([] for _ in range(ty + h - 1 - len(grid)))
    for row in grid:
        row.extend([None] * (width - len(row)))
    answer = target + "!" + _range(tx, ty, w, h)
    return dict(sheets=sheets, answer_position=answer, expected=expected,
                instruction=s["instruction"], formula=s["formula"], family="_".join(s["ops"]))


def _task(s, rng):
    books = [_book(s, rng, v) for v in range(3)]
    if len({c.sha(b["expected"]) for b in books}) != 3:
        return None
    if len({b["answer_position"] for b in books}) != 1:
        raise AssertionError("target varies within task")
    original = c.create_prompt(s["instruction"], books[0]["sheets"], books[0]["answer_position"])
    prompt = xl_plan.prompt(original)
    if len(prompt) > 1800:
        return None
    return dict(id=c.sha(prompt)[:20], prompt=prompt, books=books,
                family=books[0]["family"], formula=s["formula"])


def generate(held=False):
    """Deterministic, prefix-balanced list in the xl_cases format."""
    rng = random.Random(1412202602 if held else 1412202601)
    data, seen = [], set()
    for i in range(64 if held else 384):
        if i % 48 == 0:
            cycle = [rng.sample(opts, len(opts)) for opts in RECIPES]
        ops = cycle[i % 3].pop().split()
        for _ in range(256):
            spec = _spec(rng, ops, held)
            command = spec["formula"]
            # ASCII byte budget is a conservative upper bound for byte-level BPE.
            if len(command.encode("ascii")) > 108 or command in seen:
                continue
            row = _task(spec, rng)
            if row:
                seen.add(command)
                data.append(row)
                break
        else:
            raise RuntimeError(f"Unable to generate {ops}")
    return data


def _verify(book, candidate=None):
    """Independent in-memory execution checks targets and unchanged cells."""
    wb = Workbook()
    wb.remove(wb.active)
    try:
        for name, grid in book["sheets"].items():
            sheet = wb.create_sheet(name)
            for row in grid:
                sheet.append(row)
        tab, region = book["answer_position"].split("!")
        box = range_boundaries(region)
        x, y, x2, y2 = box
        command = book["formula"] if candidate is None else candidate
        # Empty candidate is the deletion of a one-step plan. Leave cells intact.
        changed = xl_plan.apply(wb, tab, box, command) if command else 0
        for name, grid in book["sheets"].items():
            for i, row in enumerate(grid, 1):
                for j, old in enumerate(row, 1):
                    inside = tab == name and y <= i <= y2 and x <= j <= x2
                    want = book["expected"][i-y][j-x] if inside else old
                    cell = wb[name].cell(i, j)
                    if cell.value != want or type(cell.value) is not type(want) or cell.data_type == "f":
                        raise AssertionError((command, name, i, j, want, cell.value))
        return changed
    finally:
        wb.close()


def _check_deletions(row):
    """Try every one-step deletion. A failure on one book suffices.

    Promote step two to read the original range when removing step one.
    No argument search or claim about the shortest equivalent plan.
    """
    steps = json.loads(row["formula"])
    for i in range(len(steps)):
        shorter = steps[:i] + steps[i+1:]
        if i == 0 and shorter:
            shorter[0] = [shorter[0][0], steps[0][1], *shorter[0][2:]]
        command = json.dumps(shorter, separators=(",", ":")) if shorter else ""
        try:
            for book in row["books"]:
                _verify(book, command)
        except (ValueError, AssertionError):
            continue
        raise AssertionError(("redundant step", i, row["formula"]))
    return len(steps)


def check():
    train, held = generate(), generate(True)
    rows = train + held
    assert len({r["id"] for r in rows}) == len({r["formula"] for r in rows}) == len(rows)
    assert len({c.sha(b["sheets"]) for r in rows for b in r["books"]}) == 3 * len(rows)
    for name, data in [("train", train), ("held", held)]:
        deletions = 0
        for row in data:
            changes = [_verify(book) for book in row["books"]]
            assert min(changes), row["family"]
            deletions += _check_deletions(row)
        counts = Counter(len(json.loads(r["formula"])) for r in data)
        assert max(counts.values()) - min(counts.values()) <= 1
        print(name, len(data), dict(counts), "max prompt", max(len(r["prompt"]) for r in data),
              "max bytes", max(len(r["formula"].encode("ascii")) for r in data),
              "deletions rejected", deletions)


if __name__ == "__main__":
    check()
