"""Generation of in-place editing tasks."""
import argparse
from collections import Counter
import json
import operator
import random
import re

from openpyxl.utils import get_column_letter as col, range_boundaries
import xl_cases as c
import xl_dsl_data as d
import xl_joint_view as j
import xl_pipe
import xl_plan
import xl_plan_data as base

SEED = 1412202671
RECIPES = (
    ("keep", "drop", "unique", "sort", "copy", "fill", "down", "up", "trim",
     "replace", "part", "transpose"),
    ("keep sort", "drop unique", "sort unique", "unique sort", "sort copy",
     "fill sort", "down sort", "up unique", "trim title", "trim lower",
     "digits sort", "group sort"),
    ("keep sort copy", "drop unique sort", "keep sort unique", "down unique copy",
     "up group sort", "fill keep sort", "trim lower unique", "replace title sort",
     "letters upper sort", "part lower unique", "drop copy split", "sort unique join"),
    ("keep unique sort copy", "drop sort unique copy", "down keep group sort",
     "up drop sort copy", "fill unique sort copy", "trim lower sort unique",
     "replace trim title sort", "part trim upper unique", "down keep sort unique",
     "fill drop group sort", "keep sort copy stack", "trim replace lower sort"),
)
# These operations consume the whole rectangle including the top row.
NO_HEADER = {"transpose", "drop copy split", "sort unique join", "keep sort copy stack"}
BOTH_HEADER = {"sort", "drop unique", "up group sort", "down keep group sort"}
DOMAINS = (
    ("Inbound", "Dock", "Pallets", "Status", "Bay Yard Quay Pier Lot"),
    ("Dispatch", "Driver", "Miles", "Stage", "Noah Evan Thea Lara Nico"),
    ("Tickets", "Team", "Minutes", "Queue", "Blue Lime Red Gold Navy"),
    ("Roster", "Employee", "Hours", "Shift", "Anne Tia Tom Max Zoe"),
    ("Visits", "Clinic", "Visits", "Region", "Dale Oak Park Pine Field"),
    ("Orders", "Buyer", "Units", "Status", "Ash Lee Sam Ann Ben"),
    ("Grants", "Lab", "Budget", "Phase", "Elm Cove Rise Lake Vale"),
    ("Inventory", "Depot", "Stock", "Zone", "Main East Bay West Hill"),
    ("Billing", "Client", "Amount", "Status", "Acorn Elm Vine Oak Rose"),
    ("Bookings", "Venue", "Seats", "Region", "Hall Stage Dome Arena Park"),
)
STATES = {
    "Status": ("Open", "Closed", "Pending"), "Region": ("North", "South", "West"),
    "Shift": ("Early", "Late", "Night"), "Phase": ("New", "Review", "Final"),
    "Zone": ("A1", "B2", "C3"), "Stage": ("Queued", "Sent", "Held"),
    "Queue": ("Urgent", "Normal", "Low"),
}
TEXT = frozenset("trim lower upper title part digits letters replace".split())
TESTS = {"=": operator.eq, ">=": operator.ge, "<=": operator.le, ">": operator.gt, "<": operator.lt}
PHRASES = {"=": "equal to", ">=": "at least", "<=": "at most", ">": "above", "<": "below"}
AGG = {"sum": sum, "min": min, "max": max}
NAMES = ("Mira", "Fiona", "Luca", "Tomas", "Ira", "Nadia", "Vera", "Colin", "Rosa", "Dina")
LAST = ("Green", "Baker", "Rose", "Bell", "Field", "Long", "Shaw", "Woods", "Dale", "Cross")


def _layout(rng, recipe, header, variant):
    ops = recipe.split()
    tab, key, qty, state, names = rng.choice(DOMAINS)
    text = bool(TEXT.intersection(ops))
    labels = dict(k=key, q=qty, s=state, i="Ref", v="Rep", m="Batch", pair="Route", t="Name")
    if text:
        tab = rng.choice(("Contacts", "Mailing", "Archive", "Leads", "Import"))
        fields = ["t"]
        if set(ops) & {"digits", "letters", "part"}:
            labels["t"] = rng.choice(("Code", "Tag", "Account ID", "Record"))
    elif "transpose" in ops:
        tab = rng.choice(("Grid", "Survey", "Scores", "Counts"))
        fields = list("kqsivm")[:rng.randint(3, 6)]
    elif "group" in ops:
        fields = ["k", "q"]
    elif "split" in ops:
        fields = ["s", "pair", "i"]
        labels["s"] = "Status"
        names = "HUB AIR SEA VAN RAIL"
        tab = "Freight"
        rng.shuffle(fields)
    else:
        fields = list("kqsivm")[:rng.randint(3, 6)]
        rng.shuffle(fields)
    n = len(fields) if "transpose" in ops else rng.choice((5, 6, 6, 7, 7, 8, 9, 12, 16))
    x = rng.randint(1, 7)
    y = rng.randint(1, min(4, max(1, 9-min(n, 5)-header)))
    width, height = len(fields), n + int(header)
    box = f"{col(x)}{y}:{col(x + width - 1)}{y + height - 1}"
    filt = "s" if "split" in ops or "stack" in ops or ("s" in fields and rng.randrange(2)) else "q"
    test = "=" if filt == "s" else rng.choice((">=", "<=", ">", "<"))
    states = STATES[labels["s"]]
    cutoff = rng.choice(states) if filt == "s" else rng.randint(30, 65)
    project = []
    if "copy" in ops:
        if "split" in ops:
            project = ["pair"]
        elif "stack" in ops:
            project = ["k", "q"]
            rng.shuffle(project)
        else:
            project = ["k", "q"] + rng.sample([z for z in fields if z not in "kq"],
                                               rng.randint(0, width-2))
            rng.shuffle(project)
            if project == fields:
                project.reverse()
    # User-visible terms are attached to the original fields, not temporary A/B names.
    return dict(ops=ops, header=header, x=x, y=y, n=n, tab=tab, box=box, labels=labels,
                fields=fields, text=text, names=names.split(), states=states,
                filt=filt, test=test, cutoff=cutoff, project=project, variant=variant,
                key="t" if text else "k", order="t" if text else "q",
                direction=rng.choice(("asc", "desc")), survivor=rng.choice(("first", "last")),
                method=rng.choice(tuple(AGG)), filler=rng.choice(("Unknown", "Other", "Unassigned")),
                sep=rng.choice(("/", "-", ":")), pick=rng.choice((1, -1)),
                old=rng.choice(("_", "~", "/")), new=rng.choice((" ", "-", ".")))


def _col(s, field):
    if s["header"]:
        return s["labels"][field]
    return "column " + col(s["x"] + s["fields"].index(field))


def _question(s, rng):
    """Render only business operations and relevant physical field references."""
    ops = s["ops"]
    fragments = []
    for op in ops:
        if op in ("keep", "drop"):
            field = _col(s, s["filt"])
            if s["test"] == "=":
                check = f"with '{s['cutoff']}' in {field}"
            else:
                check = rng.choice((f"with a value {PHRASES[s['test']]} {s['cutoff']} in {field}",
                                    f"where {field} {s['test']} {s['cutoff']}"))
            verb = rng.choice(("keep only rows", "leave just the records", "show only the entries")
                              if op == "keep" else ("remove rows", "delete the records", "discard all rows"))
            part = f"{verb} {check}"
        elif op == "sort":
            desc = s["direction"] == "desc"
            if s["text"]:
                part = "sort the results " + ("descending" if desc else "ascending")
            else:
                heading = _col(s, s["order"])
                direction = rng.choice(("largest first", "high to low") if desc else ("smallest first", "low to high"))
                part = rng.choice((f"sort the rows by {heading}, {direction}",
                                   f"put the rows in order by {heading} ({direction})"))
        elif op == "unique":
            side = s["survivor"]
            if s["text"]:
                part = rng.choice((f"remove duplicates, keeping the {side} occurrence",
                                   f"keep just the {side} copy of each entry"))
            else:
                field = _col(s, "k")
                part = rng.choice((f"keep the {side} row for each distinct value in {field}",
                                   f"remove duplicates based on {field}, saving the {side} row",
                                   f"save only the {side} match for each entry in {field}"))
        elif op == "group":
            metric = {"sum": "total", "min": "minimum", "max": "maximum"}[s["method"]]
            key, value = _col(s, "k"), _col(s, "q")
            if s["header"]:
                part = f"show one row per {key} with its {metric} {value}"
            else:
                part = f"group by {key} and put the {metric} for each group in {value}"
        elif op == "copy":
            fields = ", ".join(_col(s, name) for name in s["project"])
            if "split" in ops:
                part = "take only " + fields
            elif "stack" in ops:
                part = "select " + fields + " in that order"
            else:
                part = rng.choice(("show just these fields from left to right", "arrange the columns as follows",
                                   "keep only these fields in this order")) + " (" + fields + ")"
        elif op in ("up", "down"):
            side = "below" if op == "up" else "above"
            field = _col(s, "k")
            part = rng.choice((f"fill gaps in {field} from the nearest filled cell {side}",
                               f"replace each blank in {field} with the closest value {side} it"))
        elif op == "fill":
            part = rng.choice((f"put '{s['filler']}' into blank cells in {_col(s, 'k')}",
                               f"fill in missing values in {_col(s, 'k')} with '{s['filler']}'"))
        elif op == "part":
            which = "before" if s["pick"] == 1 else "after"
            part = f"keep only the part {which} '{s['sep']}' in each entry"
        elif op == "replace":
            dest = "a space" if s["new"] == " " else "'" + s["new"] + "'"
            part = f"replace every '{s['old']}' with {dest}"
        elif op == "split":
            part = f"split the route codes at '{s['sep']}' into two columns"
        elif op == "join":
            part = f"combine {_col(s, 'k')} and {_col(s, 'q')} into one column with '{s['sep']}' between them"
        else:
            part = rng.choice({
                "trim": ("strip outer spaces and reduce repeated spaces to one",
                         "remove spaces at both ends and collapse extra spaces between words"),
                "title": ("capitalize the first letter of each word and lowercase the rest",
                          "convert the names to title case"),
                "lower": ("make everything lowercase", "use lowercase throughout"),
                "upper": ("make the letters uppercase", "convert to upper case"),
                "digits": ("extract just the digits of each ID", "strip all non-numeric characters from each code"),
                "letters": ("leave only letters in each code", "strip everything except letters from each ID"),
                "stack": ("stack the values in one column, reading each row left to right before the next",
                          "make one vertical list, reading across each row in turn"),
                "transpose": ("transpose this block in place", "swap rows and columns in this square of values"),
            }[op])
        fragments.append(part)
    def capital(phrase):
        return phrase[0].upper() + phrase[1:]
    first = fragments[0]
    question = rng.choice((capital(first) + ".", "Can you " + first + "?",
                           "Please " + first + ".", "I need to " + first + ".",
                           "Could you " + first + " in place?", capital(first) + "."))
    if len(fragments) >= 2:
        question += " " + rng.choice(("Then " + fragments[1], capital(fragments[1])))
        if len(fragments) >= 3:
            question += rng.choice((", then ", " and ", ". Next, ")) + fragments[2]
        question += "."
    if len(fragments) == 4:
        question += " " + rng.choice(("Finally, " + fragments[3], capital(fragments[3]))) + "."
    lead = rng.choice(("", "", "", "Please update the existing range. ",
                       "This came from a CSV export. ", "I need this for a report. "))
    notes = []
    if s["header"]:
        notes.append("Move the headings with their columns." if "copy" in ops else
                     rng.choice(("Leave the header row alone.", "Keep the headings at the top.")))
    elif "transpose" not in ops:
        notes.append(rng.choice(("There's no header.", "The first row is data.", "No headings here.")))
    if set(ops) & {"drop", "keep", "unique", "group", "join"} or len(s["project"]) in range(1, len(s["fields"])):
        notes.append(rng.choice(("Clear any leftover cells.", "Blank out the unused part.", "Remove all leftover values.")))
    return (lead + question + " " + " ".join(notes)).strip()


def _compile(s):
    """Compile the named fields to worksheet columns, then to local A/B/... ."""
    plan = []
    fields = s["fields"]
    for op in s["ops"]:
        def field(name):
            return col((1 if plan else s["x"]) + fields.index(name))

        src = "+." if s["header"] and op != "copy" else "."
        args = []
        if op in ("keep", "drop"):
            args = [field(s["filt"]), s["test"], s["cutoff"]]
        elif op == "unique":
            args = [field(s["key"]), s["survivor"]]
        elif op == "sort":
            args = [field(s["order"]), s["direction"]]
        elif op == "group":
            args = [field("k"), s["method"], field("q")]
            fields = ["k", "q"]
        elif op == "copy":
            args = [field(name) for name in s["project"]]
            fields = s["project"]
        elif op == "join":
            args = [s["sep"], field("k"), field("q")]
        elif op == "part":
            args = [s["sep"], s["pick"]]
        elif op == "replace":
            args = [s["old"], s["new"]]
        elif op == "fill":
            args = [s["filler"]]
        elif op == "split":
            args = [s["sep"]]
        plan.append([op, src, *args])
    return json.dumps(plan, separators=(",", ":"))


def _strings(s, rng):
    n, ops = s["n"], s["ops"]
    pairs = rng.sample([(a, b) for a in NAMES for b in LAST], n)
    if "unique" in ops:
        pairs[-1] = pairs[0]
    codes = rng.sample(range(1000, 9800), n)
    for (a, b), code in zip(pairs, codes):
        if "digits" in ops or "letters" in ops:
            text = f"{a[:2]}-{code}/{b[:2]}"
        else:
            sep = s["old"] if "replace" in ops else ("   " if "trim" in ops else " ")
            text = a.swapcase() + sep + b.swapcase()
            if "trim" in ops:
                text = "  " + text + " "
            if "part" in ops:
                other = "P" + str(code)
                text = s["sep"].join([text, other] if s["pick"] == 1 else [other, text])
        yield {"t": text}


def _records(s, rng):
    """Sample concrete records, including rows on both sides of any threshold."""
    ops, n = s["ops"], s["n"]
    if s["text"]:
        return list(_strings(s, rng))
    if "transpose" in ops:
        cells = iter(rng.sample(range(10, 990), n*n))
        return [{name: next(cells) for name in s["fields"]} for _ in range(n)]
    values = rng.sample(range(1, 101), n)
    states = rng.choices(s["states"], k=n)
    retained = set(range(n))
    if "keep" in ops or "drop" in ops:
        size = n//2 if "stack" in ops else rng.randint(max(3, n//2), n-1)
        retained = set(rng.sample(range(n), size))
        hit = retained if "keep" in ops else set(range(n)) - retained
        if s["filt"] == "s":
            others = [x for x in s["states"] if x != s["cutoff"]]
            states = [s["cutoff"] if i in hit else rng.choice(others) for i in range(n)]
        else:
            matches = TESTS[s["test"]]
            for yes in (True, False):
                indices = [i for i in range(n) if (i in hit) == yes]
                possible = [v for v in range(1, 101) if matches(v, s["cutoff"]) == yes]
                # Include the boundary in every book to distinguish strictness.
                drawn = rng.sample(possible, len(indices))
                if s["cutoff"] in possible and s["cutoff"] not in drawn:
                    drawn[0] = s["cutoff"]
                for i, v in zip(indices, drawn):
                    values[i] = v
    keys = rng.choices(s["names"], k=n)
    if "unique" in ops or "group" in ops:
        a, b, other = rng.sample(sorted(retained), 3)
        keys[a], keys[other] = rng.sample(s["names"], 2)
        keys[b] = keys[a]
    if set(ops) & {"down", "up", "fill"}:
        allowed = [i for i in range(n)
                   if (i or "down" not in ops) and (i < n-1 or "up" not in ops)]
        blank = rng.choice([i for i in allowed if i in retained])
        keys[blank] = None
        if n >= 7:
            keys[rng.choice([i for i in allowed if i != blank])] = None
    ids = rng.sample(range(100, 999), n)
    return [dict(k=keys[i], q=values[i], s=states[i], i=ids[i],
                 m="B" + str(rng.randint(10, 99)), v=rng.choice(NAMES),
                 pair=keys[i] + s["sep"] + str(ids[i]) if "split" in ops else None)
            for i in range(n)]


def _oracle(s, records):
    """Reference over records, with no plan parsing, action API or Excel calls."""
    data = [dict(record) for record in records]
    fields = s["fields"]
    for op in s["ops"]:
        if op in ("keep", "drop"):
            predicate = TESTS[s["test"]]
            data = [r for r in data if predicate(r[s["filt"]], s["cutoff"]) == (op == "keep")]
        elif op == "sort":
            def key(r):
                value = r[s["order"]]
                return value.casefold() if isinstance(value, str) else value
            data = sorted(data, key=key, reverse=s["direction"] == "desc")
        elif op == "unique":
            values = [str(r[s["key"]]).casefold() for r in data]
            if s["survivor"] == "first":
                data = [r for i, r in enumerate(data) if values[i] not in values[:i]]
            else:
                data = [r for i, r in enumerate(data) if values[i] not in values[i+1:]]
        elif op == "group":
            distinct = list(dict.fromkeys(r["k"] for r in data))
            data = [dict(k=name, q=AGG[s["method"]]([r["q"] for r in data if r["k"] == name]))
                    for name in distinct]
            fields = ["k", "q"]
        elif op == "copy":
            fields = s["project"]
        elif op == "join":
            data = [dict(out=s["sep"].join((r["k"], str(r["q"])))) for r in data]
            fields = ["out"]
        elif op == "stack":
            data = [dict(out=r[f]) for r in data for f in fields]
            fields = ["out"]
        elif op == "split":
            a, b = fields[0], s["sep"]
            data = [dict(route=r[a].partition(b)[0], code=r[a].partition(b)[2]) for r in data]
            fields = ["route", "code"]
        elif op == "transpose":
            data = [{k: data[j][name] for j, k in enumerate(fields)} for name in fields]
        elif op in ("down", "up", "fill"):
            for i, r in enumerate(data):
                if r["k"] is None:
                    if op == "fill":
                        r["k"] = s["filler"]
                    else:
                        candidates = records[:i][::-1] if op == "down" else records[i+1:]
                        r["k"] = next(z["k"] for z in candidates if z["k"] is not None)
        elif op in TEXT:
            for r in data:
                value = r["t"]
                if op == "part":
                    value = value.partition(s["sep"])[0 if s["pick"] == 1 else 2]
                elif op == "trim":
                    value = re.sub(r"\s+", " ", value.strip())
                elif op == "replace":
                    value = s["new"].join(value.split(s["old"]))
                elif op == "digits":
                    value = re.sub("[^0-9]", "", value)
                elif op == "letters":
                    value = re.sub("[^A-Za-z]", "", value)
                else:
                    value = {"upper": str.upper, "lower": str.lower, "title": str.title}[op](value)
                r["t"] = value
        else:
            raise ValueError(op)
    # Pad the exact original rectangle, including obsolete headings on projection.
    result = [[s["labels"][name] for name in fields]] if s["header"] else []
    result += [[r[name] for name in fields] for r in data]
    assert 0 < len(data) <= s["n"] and len(fields) <= len(s["fields"])
    width = len(s["fields"])
    result = [row + [None]*(width-len(row)) for row in result]
    result.extend([[None]*width for _ in range(s["n"]-len(data))])
    return result


def _deletions(s, command):
    """Single-step omissions. Rebase local column names if the first step goes."""
    steps = json.loads(command)
    for skip in range(len(steps)):
        shorter = [step[:] for i, step in enumerate(steps) if i != skip]
        if not shorter:
            yield ""
            continue
        if skip == 0:
            head = shorter[0]
            args = {"sort": [2], "keep": [2], "drop": [2], "unique": [2],
                    "group": [2, 4], "copy": range(2, len(head)),
                    "join": range(3, len(head))}.get(head[0], [])
            for idx in args:
                head[idx] = col(s["x"] + ord(head[idx]) - ord("A"))
        yield json.dumps(shorter, separators=(",", ":"))


def _book(s, rng, command, question):
    data = _records(s, rng)
    names = s["fields"]
    source = [[s["labels"][name] for name in names]] if s["header"] else []
    source += [[r[name] for name in names] for r in data]
    expected = _oracle(s, data)
    if source == expected:
        return None
    if "group" in s["ops"]:
        # A tie between distinct groups would admit multiple sorted outputs.
        totals = [line[1] for line in expected if type(line[1]) is int]
        if len(totals) != len(set(totals)):
            return None
    x, y = s["x"], s["y"]
    w, h = len(names), len(source)
    grid = [[None]*(x+w+1) for _ in range(y+h)]
    for i, line in enumerate(source):
        grid[y-1+i][x-1:x-1+w] = line
    # Deliberately put non-target notes beside some blocks. All values outside
    # the target are checked for preservation by base._verify.
    if s["variant"] % 3 == 1:
        grid[y-1][x+w] = rng.choice(("Internal", "Draft", "Reviewed"))
    elif s["variant"] % 3 == 2:
        grid[-1][x-1] = rng.choice(("End", "Checked", "Archive"))
    else:
        grid = [row[:-2] for row in grid[:-1]]
    book = dict(sheets={s["tab"]: grid}, answer_position=s["tab"]+"!"+s["box"],
                expected=expected, formula=command, instruction=question, family="_".join(s["ops"]))
    # The answer was fixed above. Reject even a single redundant step on any
    # of the three variants. This does not claim global minimality of the plan.
    assert base._verify(book) > 0
    for shorter in _deletions(s, command):
        try:
            base._verify(book, shorter)
        except (ValueError, AssertionError):
            continue
        return None
    return book


def _episode(rng, recipe, header, variant, seen, known_inputs):
    for _ in range(64):
        s = _layout(rng, recipe, header, variant)
        question, command = _question(s, rng), _compile(s)
        if len(question.split()) > 80:
            continue
        assert xl_pipe.decode(xl_pipe.encode(command)) == command
        books, outputs, inputs = [], set(), set()
        for attempt in range(40):
            book = _book(s, rng, command, question)
            if book is None:
                continue
            inp, out = c.sha(book["sheets"]), c.sha(book["expected"])
            if inp in inputs or inp in known_inputs or out in outputs:
                continue
            books.append(book)
            inputs.add(inp)
            outputs.add(out)
            if len(books) == 3:
                break
        if len(books) != 3:
            continue
        first = books[0]
        prompt = xl_plan.prompt(c.create_prompt(question, first["sheets"], first["answer_position"]))
        original = dict(id=c.sha(prompt)[:20], books=books, family=first["family"],
                        prompt=prompt, formula=command)
        row = j.adapt(original, "S")
        if row["id"] in seen or len(row["prompt"]) > 1970:
            continue
        seen.add(row["id"])
        known_inputs.update(inputs)
        return row
    raise ValueError(("generation exhausted", recipe, header))


def generate(n=480):
    """Generate only training records. Every block has 48 headers and 48 families."""
    if n not in (96, 192, 288, 384, 480):
        raise ValueError(n)
    rng = random.Random(SEED)
    rows, seen, known_inputs = [], set(), set()
    for block in range(n//96):
        groups = []
        for recipes in RECIPES:
            work = [(recipe, bit) for recipe in recipes for bit in (0, 1)]
            rng.shuffle(work)
            groups.append(work)
        for group in zip(*groups):
            for recipe, bit in rng.sample(list(group), 4):
                header = recipe in BOTH_HEADER or (recipe not in NO_HEADER and bool(bit))
                rows.append(_episode(rng, recipe, header, 2*block + bit, seen, known_inputs))
    return rows


def _audit(rows):
    assert len(rows) == 480
    assert len({r["id"] for r in rows}) == len({r["origin"] for r in rows}) == 480
    assert len({r["prompt"] for r in rows}) == 480 and len(d._books(rows)) == 1440
    for start in range(0, 480, 96):
        block = rows[start:start+96]
        assert Counter(len(j.actions(r)) for r in block) == {1: 24, 2: 24, 3: 24, 4: 24}
        assert len({r["family"] for r in block}) == 48
        assert sum(_has_header(r) for r in block) == 48
    blanked = shrinking = narrow = cleaned = 0
    geometries = set()
    for row in rows:
        assert len(row["books"]) == 3 and len({c.sha(b["expected"]) for b in row["books"]}) == 3
        assert len({b["answer_position"] for b in row["books"]}) == 1
        assert all(src in (".", "+.") for _, src, _ in xl_plan.parse(row["formula"]))
        assert xl_pipe.decode(xl_pipe.encode(row["formula"])) == row["formula"]
        every_shrank = every_narrowed = True
        for b in row["books"]:
            assert b["formula"] == row["formula"]
            tab, rg = b["answer_position"].rsplit("!", 1)
            x, y, xx, yy = range_boundaries(rg)
            geometries.add((x, y, xx, yy))
            src = [line[x-1:xx] for line in b["sheets"][tab][y-1:yy]]
            out = b["expected"]
            assert src != out and len(out) == len(src) and all(len(line) == xx-x+1 for line in out)
            every_shrank &= all(v is None for v in out[-1])
            every_narrowed &= all(line[-1] is None for line in out)
            blanked += sum(a is not None and z is None for left, right in zip(src, out)
                           for a, z in zip(left, right))
            cleaned += int(any(None in line for line in src))
        shrinking += int(every_shrank)
        narrow += int(every_narrowed)
    assert shrinking and narrow and blanked and cleaned
    return dict(seed=SEED, n_inplace=480, headers=sum(_has_header(r) for r in rows),
                shrinking=shrinking, narrowed=narrow, cells_cleared=blanked,
                inputs_with_gaps=cleaned, target_geometries=len(geometries),
                changed_books=3*len(rows), equations=0, repeated_books=0, repeated_prompts=0,
                max_question_words=max(len(b["instruction"].split()) for r in rows for b in r["books"]),
                omissions=3*sum(len(j.actions(r)) for r in rows))


def _has_header(row):
    # A standalone column permutation moves, rather than preserves, headings.
    if row["family"] == "copy":
        return "Move the headings" in row["books"][0]["instruction"]
    return xl_plan.parse(row["formula"])[0][1] == "+."
