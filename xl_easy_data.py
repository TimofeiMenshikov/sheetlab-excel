"""Basic formula generation and structural checks."""
from collections import Counter, namedtuple
from datetime import date, timedelta
import json
import random
import string

from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter, range_boundaries

import calc
import xl_cases as c


FAMILIES = ("sum", "min", "max", "average", "counta", "countif", "sumif",
            "lookup", "text", "days", "arithmetic", "if")
PREFIXES = (96, 384, 960)
SEEDS = (2026121411, 2026121412)
Domain = namedtuple("Domain", "tab item items value qty rate start end label code note")
DOMAINS = (
    (
        Domain("Orders", "order", "orders", "Order value", "Units", "Unit price", "Ordered", "Shipped", "Store", "SKU", "Note"),
        Domain("Freight", "shipment", "shipments", "Charge", "Crates", "Rate per crate", "Pickup", "Arrival", "Depot", "Route code", "Driver note"),
        Domain("Sales", "sale", "sales", "Revenue", "Items", "Price per item", "Sold", "Delivered", "Region", "Product code", "Comment"),
        Domain("Bookings", "booking", "bookings", "Room charge", "Nights", "Nightly rate", "Check-in", "Check-out", "Hotel", "Room code", "Guest request"),
        Domain("Repairs", "repair", "repairs", "Labor cost", "Hours", "Hourly rate", "Opened", "Closed", "Team", "Job code", "Fault report"),
        Domain("Prints", "print job", "print jobs", "Bill", "Pages", "Price per page", "Submitted", "Printed", "Shop", "Batch code", "Print note"),
        Domain("Rentals", "rental", "rentals", "Rental fee", "Days", "Daily rate", "Start", "Return", "Branch", "Asset tag", "Condition"),
        Domain("Classes", "class", "classes", "Tuition", "Students", "Fee per student", "First class", "Last class", "Campus", "Class code", "Feedback"),
    ),
    (
        Domain("Events", "event", "events", "Ticket income", "Seats", "Seat price", "Announced", "Held", "Venue", "Event tag", "Organizer memo"),
        Domain("Storage", "lease", "leases", "Rent", "Bins", "Cost per bin", "Move-in", "Move-out", "Warehouse", "Bay code", "Memo"),
        Domain("Catering", "function", "functions", "Catering cost", "Guests", "Rate per guest", "Reserved", "Served", "Kitchen", "Menu ID", "Diet request"),
        Domain("Projects", "project", "projects", "Budget", "Weeks", "Weekly cost", "Kickoff", "Completion", "Office", "Project tag", "Review"),
        Domain("Licenses", "license", "licenses", "License fee", "Users", "Cost per user", "Activated", "Expires", "Vendor", "Plan ID", "Restriction"),
        Domain("Tours", "tour", "tours", "Fare", "Passengers", "Fare per passenger", "Departure", "Homecoming", "Guide", "Tour tag", "Special request"),
    ),
)
LABELS = (("Dale", "Arden", "Grove", "Oak", "Central", "Dune"),
          ("Pine", "Glade", "Bluff", "Maple", "River", "Park"))
NOTES = (("Check", "OK", "Pending", "Revised", "Call back", "N/A"),
         ("See email", "Approved", "Waiting", "Filed", "Verify", "On hold"))
CONDITIONS = {">": ("more than", "above"), ">=": ("at least", "no less than"),
              "<": ("less than", "below"), "<=": ("at most", "no more than")}
EPOCH = date(1899, 12, 30)


def _layout(rng, kind, i, held):
    domain = rng.choice(DOMAINS[held])
    names = dict(id=domain.item.title() + " ID", v=domain.value, q=domain.qty, r=domain.rate,
                 a=domain.start, b=domain.end, c=domain.label, t=domain.code, m=domain.note,
                 p=("Paid", "Advance")[held], req=("Wanted ID", "Selected ID")[held],
                 limit=("Cutoff", "Limit")[held], out=rng.choice(("Report", "Result", None)))
    mode = {"arithmetic": ("product", "balance", "ratio")[i % 3],
            "text": ("prefix", "suffix", "before", "after")[i % 4],
            "if": ("flag", "amount")[i % 2]}.get(kind, kind)
    header = rng.randint(1, 3)
    # Column formulas cover each record. Summaries and lookups sit beside
    # their source table. Its last data row is always the last worksheet row.
    aligned = kind in ("text", "days", "arithmetic", "if")
    threshold = kind in ("countif", "sumif")
    if aligned:
        h = n = (16 if i % 8 == 0 else rng.randint(3, 15))
    else:
        multi = threshold and i % 2 == 1 or kind == "lookup" and i % 4 != 0
        h = rng.randint(2, 16) if multi else 1
        n = rng.randint(max(7, h + 5), (24 if i % 3 == 0 else 120) - header)
    query = "req" if kind == "lookup" else "limit" if threshold and h > 1 else None
    raw = ["id", "c"]
    if mode == "product":
        raw += ["q", "r"]
    else:
        raw += ["v", "q"]
    if kind == "days":
        raw += ["a", "b"]
    if mode == "balance":
        raw.append("p")
    if kind == "counta" or rng.random() < 0.4:
        raw.append("m")
    if kind == "text" or rng.random() < 0.35:
        raw.append("t")
    rng.shuffle(raw)
    side = [query, "out"] if query else ["out"]
    if not aligned and rng.random() < 0.25:
        fields = side + [None] * rng.randint(1, 3) + raw
    elif aligned and rng.random() < 0.4:
        fields = raw[:]
        fields.insert(rng.randrange(len(fields) + 1), "out")
    else:
        fields = raw + [None] * rng.randint(0 if aligned else 1, 3) + side
    fields = [None] * rng.randint(0, min(3, 16 - len(fields))) + fields
    cols = {k: get_column_letter(j) for j, k in enumerate(fields, 1) if k}
    start = header + 1
    pos = cols["out"] + str(start)
    if h > 1:
        pos += ":" + cols["out"] + str(header + h)
    return dict(domain=domain, names=names, fields=fields, cols=cols, header=header,
                n=n, h=h, query=query, family=kind, mode=mode, held=held,
                position=domain.tab + "!" + pos, condition=rng.choice(tuple(CONDITIONS)),
                threshold=rng.randint(10, 55), width=rng.randint(2, 4), sep=rng.choice(("-", "/", "_")),
                flags=rng.choice((("Check", "OK"), ("Review", "Clear"), ("High", "Low"))))


def _question(s, rng):
    d, kind, mode, held = s["domain"], s["family"], s["mode"], s["held"]
    v, q, code, name = d.value, d.qty, d.code, s["names"]["id"]
    key = s["names"]["req"]
    singular = s["h"] == 1
    test = CONDITIONS[s["condition"]][held]
    cutoff = s["threshold"]
    if kind in ("min", "max"):
        word = ("lowest", "smallest") if kind == "min" else ("highest", "largest")
        return rng.choice((
            (f"What's the {word[0]} {v.lower()} in this list of {d.items}?",
             f"Looking at all the {d.items}, how much was the {word[0]} {v.lower()}?",
             f"I'm comparing {d.items}. Which number in {v} is the {word[0]}?",
             f"Can you find the {word[0]} figure in {v}? I only need the amount."),
            (f"Of all the {d.items} listed, what's the {word[1]} value under {v}?",
             f"Could you pull out the {word[1]} figure recorded for {v.lower()}?",
             f"I need the {word[1]} {v.lower()} for a single {d.item}. What is it?"),
        )[held])
    if kind == "sum":
        return rng.choice((
            (f"What do the numbers in {v} add up to?",
             f"Can you give me a grand total for {v} across all the {d.items}?",
             f"I'm closing the books. How much is the {v.lower()} in total?",
             f"How much do we have altogether in the {v} column?"),
            (f"What's the combined {v.lower()} for all these {d.items}?",
             f"Could you add up every entry under {v} for my report?",
             f"I need one overall figure for {v}. What is the total?"),
        )[held])
    if kind == "average":
        return rng.choice((
            (f"What's the average {v.lower()} per {d.item}?",
             f"Could you work out the mean of the values in {v}?",
             f"I need an average for {v}, giving each {d.item} the same weight.",
             f"On average, how much is the {v.lower()} across these {d.items}?"),
            (f"What is the arithmetic mean for {v} across the whole list?",
             f"If each {d.item} counts once, what does the {v.lower()} average out to?",
             f"Can I get a simple average of the figures under {v}?"),
        )[held])
    if kind == "counta":
        return rng.choice((
            (f"How many {d.items} have something entered in {d.note}?",
             f"Could you count the nonempty entries under {d.note}?",
             f"I want to see how often people filled in {d.note}. How many rows was that?"),
            (f"How many of the {d.items} have a {d.note.lower()} recorded?",
             f"Can you tell me how many entries in {d.note} aren't blank?"),
        )[held])
    if kind in ("countif", "sumif"):
        if singular:
            question = (f"How many {d.items} have" if kind == "countif"
                        else f"What's the total {v.lower()} for {d.items} with")
            comparison = {">": "more than", "<": "fewer than", ">=": "at least", "<=": "at most"}[s["condition"]]
            return rng.choice((
                f"{question} {comparison} {cutoff} {q.lower()}?",
                f"I'm looking at rows where the value in {q} is {test} {cutoff}. " +
                ("How many rows qualify?" if kind == "countif" else f"What does {v} add up to for those rows?")))
        mark = s["names"]["limit"]
        return (f"For each number under {mark}, consider only rows where the value in {q} is {test} that number. " +
                (f"How many {d.items} qualify?" if kind == "countif" else f"What's their combined {v.lower()}?"))
    if kind == "lookup":
        requested = f"the ID under {key}" if singular else f"each ID under {key}"
        return rng.choice((
            (f"Can you look up the {v.lower()} for {requested}? Match it to {name}.",
             f"I've picked out {requested}. Could you find the corresponding {v.lower()} using {name}?"),
            (f"Which {v.lower()} goes with {requested}? The original identifiers are in {name}.",
             f"Please match {requested} against {name} and bring back the matching {v.lower()}."),
        )[held])
    if kind == "text":
        what = {"prefix": f"first {s['width']} characters", "suffix": f"last {s['width']} characters",
                "before": f"text before the '{s['sep']}'", "after": f"text after the '{s['sep']}'"}[mode]
        return rng.choice((
            (f"How can I pull out the {what} from each {code}?",
             f"I only need the {what} of each {code}. Could you extract that for every row?"),
            (f"Could you keep just the {what} from every entry in {code}?",
             f"From each {code}, can I get the {what} on its own?"),
        )[held])
    if kind == "days":
        return rng.choice((
            (f"{d.start} and {d.end} are Excel date serials. How many days passed between those dates for each {d.item}?",
             f"I imported {d.start} and {d.end} as Excel serial numbers. What's the elapsed time in days on each row?"),
            (f"For each {d.item}, how many calendar days elapsed from {d.start} to {d.end}? Both dates are Excel serial numbers.",
             f"These are Excel serial dates. Can you tell me how many days {d.end} falls after {d.start} for each record?"),
        )[held]) + " Same-day means zero."
    if mode == "product":
        return rng.choice((
            f"How much does each {d.item} cost at the listed {d.rate.lower()}? Use {q} for the quantity.",
            f"Can you work out the cost of each {d.item} from {q} and {d.rate}?",
            f"What is the charge per row if I pay the {d.rate.lower()} for all the {q.lower()}?"))
    if mode == "balance":
        paid = s["names"]["p"]
        return rng.choice((
            f"How much is still due on each {d.item} after deducting {paid} from {v}?",
            f"Can you show the balance per row? Start with {v} and subtract {paid}."))
    if mode == "ratio":
        return rng.choice((
            f"What is the {v.lower()} per {q.lower()[:-1]} for each {d.item}? Use the number in {q}.",
            f"Can you divide {v} by {q} for each {d.item}? Keep the full precision."))
    assert kind == "if"
    yes, no = s["flags"]
    if mode == "flag":
        return rng.choice((
            f"Could you mark a row '{yes}' when the number in {q} is {test} {cutoff} and '{no}' otherwise?",
            f"I want a label for each {d.item}. Use '{yes}' if the value in {q} is {test} {cutoff}, and '{no}' for the rest."))
    return (f"For each {d.item}, could you show the {v.lower()} only when the number in {q} is {test} {cutoff}? "
            "Put zero for the others.")


def _formula(s):
    """Compile the selected operation using the actual physical column order."""
    cols, top, end = s["cols"], s["header"] + 1, s["header"] + s["n"]
    kind, mode = s["family"], s["mode"]

    def cell(k):
        return f"{cols[k]}{top}"

    def span(k):
        col = cols[k]
        if s["h"] == 1:
            return f"{col}{top}:{col}{end}"
        return "$%s$%d:$%s$%d" % (col, top, col, end)

    if kind in ("sum", "min", "max", "average", "counta"):
        field = "m" if kind == "counta" else "v"
        return f"={kind.upper()}({span(field)})"
    if kind in ("countif", "sumif"):
        op = s["condition"]
        criterion = f'"{op}"&{cell("limit")}' if s["query"] else f'"{op}{s["threshold"]}"'
        extra = "," + span("v") if kind == "sumif" else ""
        return f'={kind.upper()}({span("q")},{criterion}{extra})'
    if kind == "lookup":
        return f'=INDEX({span("v")},MATCH({cell("req")},{span("id")},0))'
    if kind == "text":
        x = cell("t")
        cut = f'FIND("{s["sep"]}",{x})'
        return {"prefix": f'=LEFT({x},{s["width"]})', "suffix": f'=RIGHT({x},{s["width"]})',
                "before": f"=LEFT({x},{cut}-1)", "after": f"=RIGHT({x},LEN({x})-{cut})"}[mode]
    if kind == "days":
        return f'={cell("b")}-{cell("a")}'
    if kind == "arithmetic":
        a, op, b = {"product": ("q", "*", "r"), "balance": ("v", "-", "p"), "ratio": ("v", "/", "q")}[mode]
        return "=" + cell(a) + op + cell(b)
    if kind == "if":
        yes, no = s["flags"]
        branches = f'"{yes}","{no}"' if mode == "flag" else cell("v") + ",0"
        return f'=IF({cell("q")}{s["condition"]}{s["threshold"]},{branches})'
    raise ValueError(kind)


def _logical(s, rng, version):
    """Sample named records before laying them out. Dates never leave Python."""
    n, h, kind = s["n"], s["h"], s["family"]
    ids = rng.sample(range(10001, 99999), n)
    cutoff = s["threshold"]
    requests = [None] * h
    quantities = [rng.randint(1, 80) for _ in range(n)]
    if kind in ("sumif", "countif"):
        # Include every exact boundary plus smaller and larger observations.
        requests = [cutoff + i for i in range(h)]
        rng.shuffle(requests)
        small = rng.randint(1, n - h - 1)
        quantities = (requests + [rng.randrange(1, cutoff) for _ in range(small)] +
                      [rng.randint(cutoff + h, 90) for _ in range(n - h - small)])
        rng.shuffle(quantities)
    if kind == "if":
        quantities[:3] = [cutoff + (j + version) % 3 - 1 for j in range(3)]
    if kind == "lookup":
        requests = rng.sample(ids[1:], h)
    blank = set(rng.sample(range(1, n), rng.randint(1, n - 2)))
    values = rng.sample(range(50, 9000), n)
    records = []
    for j in range(n):
        start = date(2020, 1, 1) + timedelta(days=rng.randrange(1700))
        end = start + timedelta(days=(0 if j == version else rng.randint(1, 120)))
        # Letters on both sides keep extracted codes as text after recalculation.
        prefix = "".join(rng.choices(string.ascii_uppercase, k=rng.randint(2, 5)))
        suffix = "".join(rng.choices(string.ascii_uppercase, k=rng.randint(2, 5)))
        if s["mode"] == "prefix":
            prefix = prefix.ljust(s["width"], "X")
        if s["mode"] == "suffix":
            suffix = suffix.rjust(s["width"], "X")
        records.append(dict(id=ids[j], c=rng.choice(LABELS[s["held"]]), v=values[j],
                            p=rng.randrange(1, values[j]), q=quantities[j], r=rng.randint(2, 90),
                            m=None if j in blank else rng.choice(NOTES[s["held"]]),
                            a=(start - EPOCH).days, b=(end - EPOCH).days, elapsed=(end - start).days,
                            t=prefix + s["sep"] + suffix, prefix=prefix, suffix=suffix))
    return records, requests


def _answer(s, records, requests):
    """Independent Python oracle over named records. No Excel strings as inputs."""
    kind, mode = s["family"], s["mode"]
    values = [r["v"] for r in records]

    def meets(row, cut):
        q = row["q"]
        return {">": q > cut, "<": q < cut, ">=": q >= cut, "<=": q <= cut}[s["condition"]]

    if kind in ("sum", "min", "max", "average"):
        apply = {"sum": sum, "min": min, "max": max, "average": lambda v: sum(v) / len(v)}
        return [[apply[kind](values)]]
    if kind == "counta":
        return [[sum(r["m"] is not None for r in records)]]
    if kind == "countif":
        return [[sum(meets(r, cut) for r in records)] for cut in requests]
    if kind == "sumif":
        return [[sum(r["v"] for r in records if meets(r, cut))] for cut in requests]
    if kind == "lookup":
        by_id = {r["id"]: r["v"] for r in records}
        return [[by_id[ident]] for ident in requests]
    if kind == "if":
        result = []
        for r in records:
            yes, no = s["flags"] if mode == "flag" else (r["v"], 0)
            result.append([yes if meets(r, s["threshold"]) else no])
        return result
    extract = {"days": lambda r: r["elapsed"],
               "product": lambda r: r["q"] * r["r"], "balance": lambda r: r["v"] - r["p"],
               "ratio": lambda r: r["v"] / r["q"], "prefix": lambda r: r["prefix"][:s["width"]],
               "suffix": lambda r: r["suffix"][-s["width"]:], "before": lambda r: r["prefix"],
               "after": lambda r: r["suffix"]}
    return [[extract[mode](r)] for r in records]


def _book(s, rng, version):
    records, requests = _logical(s, rng, version)
    header = [s["names"].get(k) for k in s["fields"]]
    grid = [[None] * len(header) for _ in range(s["header"] - 1)] + [header]
    for i, record in enumerate(records):
        if s["query"] and i < s["h"]:
            record[s["query"]] = requests[i]
        grid.append([record.get(k) for k in s["fields"]])
    return dict(sheets={s["domain"].tab: grid}, answer_position=s["position"],
                expected=_answer(s, records, requests), family=s["family"],
                formula=s["formula"], instruction=s["instruction"])


def generate(held=False):
    """One shuffled example per family per round, with 8 or 80 rounds."""
    rng = random.Random(SEEDS[held])
    rows = []
    for i in range(8 if held else 80):
        for kind in rng.sample(FAMILIES, len(FAMILIES)):
            s = _layout(rng, kind, i, held)
            s["instruction"] = _question(s, rng)
            s["formula"] = _formula(s)
            for _ in range(64):
                books = [_book(s, rng, v) for v in range(3)]
                if len({c.sha(b["expected"]) for b in books}) == 3:
                    break
            else:
                raise RuntimeError(kind)
            prompt = c.create_prompt(s["instruction"], books[0]["sheets"], s["position"])
            rows.append(dict(id=c.sha(prompt)[:20], prompt=prompt, books=books,
                             family=kind, formula=s["formula"]))
    return rows



def metadata(rows):
    """JSON-compatible aggregate counts. No flags implying Calc execution."""
    first = [row["books"][0] for row in rows]
    grids = [next(iter(b["sheets"].values())) for b in first]
    heights = Counter(len(b["expected"]) for b in first)
    text = sum(type(b["expected"][0][0]) is str for b in first)
    headers = Counter(range_boundaries(b["answer_position"].split("!")[1])[1] - 1 for b in first)
    return dict(dataset=c.sha(rows), tasks=len(rows), books=sum(len(row["books"]) for row in rows),
                families=dict(Counter(row["family"] for row in rows)),
                prefix_families={str(n): dict(Counter(row["family"] for row in rows[:n]))
                                 for n in PREFIXES if n <= len(rows)},
                scalar=heights[1], column=len(rows)-heights[1], text=text, numeric=len(rows)-text,
                target_rows={str(k): v for k, v in heights.items()},
                header_rows={str(k): v for k, v in headers.items()},
                distinct_questions=len({b["instruction"] for b in first}),
                distinct_formulas=len({r["formula"] for r in rows}),
                max_sheet_rows=max(map(len, grids)), max_sheet_cols=max(len(g[0]) for g in grids),
                max_question_words=max(len(b["instruction"].split()) for b in first),
                max_prompt_chars=max(len(row["prompt"]) for row in rows))


def _validate(row):
    books = row["books"]
    assert len(books) == 3 and len({c.sha(b["expected"]) for b in books}) == 3
    assert len({b["answer_position"] for b in books}) == 1
    assert len({b["instruction"] for b in books}) == 1
    assert len(books[0]["instruction"].split()) <= 80 and "choices" not in row
    assert row["id"] == c.sha(row["prompt"])[:20]
    assert row["prompt"] == c.create_prompt(books[0]["instruction"], books[0]["sheets"],
                                           books[0]["answer_position"])
    for b in books:
        name, rg = b["answer_position"].split("!")
        x, y, x2, y2 = range_boundaries(rg)
        assert list(b["sheets"]) == [name] and x == x2 and 2 <= y <= 4
        grid, expected = b["sheets"][name], b["expected"]
        assert y2 <= len(grid) <= 120 and x <= len(grid[0]) <= 16
        assert all(len(line) == len(grid[0]) for line in grid)
        assert all(grid[j-1][x-1] is None for j in range(y, y2 + 1))
        assert len(expected) == y2-y+1 and 1 <= len(expected) <= 16
        assert all(len(line) == 1 and type(line[0]) in (str, int, float) and line[0] != ""
                   for line in expected)
        assert all(any(v is not None for v in line) for line in grid[y-2:])
        assert b["formula"] == row["formula"] and b["family"] == row["family"]
    # The geometry is fixed within a triple. Translation checks every fill
    # position without launching a spreadsheet program or writing a workbook.
    col = get_column_letter(x)
    formula = calc.formula(row["formula"])
    translator = Translator(formula, origin=col + str(y))
    for j in range(y, y2 + 1):
        calc.formula(translator.translate_formula(col + str(j)))
