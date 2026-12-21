"""Multi-column and multi-row formula generation."""
import argparse
from bisect import bisect_right
from collections import Counter
from datetime import date, timedelta
from itertools import accumulate
import json
from random import Random
import string

from openpyxl.formula.translate import Translator
from openpyxl.utils import get_column_letter, range_boundaries

import calc
import xl_cases as c


FAMILIES = ("running", "rolling", "share", "weighted", "tier", "matrix",
            "pivot", "grid", "duplicate", "blank", "text", "date")
SEEDS = (64051211, 64051212)
LIMIT = 900  # ASCII bytes for prompt + formula, leaving space for the chat template.
DOMAINS = (
    (("Invoices", "Branch", "Amount", "Units", "Unit cost"),
     ("Timesheet", "Team", "Pay", "Hours", "Hourly rate"),
     ("Dispatch", "Depot", "Charge", "Parcels", "Fee per parcel"),
     ("Bookings", "Hotel", "Revenue", "Nights", "Nightly rate"),
     ("Workshops", "Site", "Fees", "Seats", "Seat price"),
     ("Factory", "Plant", "Cost", "Parts", "Cost per part")),
    (("Rentals", "Station", "Rent", "Days", "Daily rate"),
     ("Tickets", "Venue", "Sales", "Tickets", "Ticket price"),
     ("Storage", "Warehouse", "Expense", "Bins", "Cost per bin"),
     ("Freight", "Port", "Bill", "Crates", "Price per crate")),
)
GROUPS = (("Dale", "East", "Oak", "Vale", "Lime", "York", "Hill", "Lake"),
          ("Pine", "Leeds", "Dune", "Bonn", "Porto", "Hull", "Nice", "Bend"))
MONTHS = "Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec".split()
EPOCH = date(1899, 12, 30)


def cell(x, y, lock=""):
    return ("$" if "x" in lock else "") + get_column_letter(x) + ("$" if "y" in lock else "") + str(y)


def span(x, y, width, height, sheet="", lock="xy"):
    prefix = ("'" + sheet + "'!" if " " in sheet else sheet + "!") if sheet else ""
    return prefix + cell(x, y, lock) + ":" + cell(x + width - 1, y + height - 1, lock)


class Book:
    """Layout choices use one stream. Record values use a different stream per case."""
    def __init__(self, seed, held, version, round_id):
        self.r = Random(seed)
        self.v = Random((seed << 3) + version + 1)
        self.held, self.i, self.version = held, round_id, version
        self.tab, self.group, self.amount, self.qty, self.rate = self.r.choice(DOMAINS[held])
        self.labels = GROUPS[held]
        self.pages = {}
        self.x, self.y = self.r.randint(1, 3), self.r.randint(1, 3)
        self.n = self.r.randint(5, 18)
        self.title = self.r.choice(("", "", "Weekly report", "Data export", "Current period"))

    def put(self, sheet, x, y, data):
        values = self.pages.setdefault(sheet, {})
        for j, line in enumerate(data):
            for i, value in enumerate(line):
                key = (x+i, y+j)
                if key in values:
                    raise ValueError(f"Overlapping source tables at {key}")
                values[key] = value

    def table(self, sheet, x, y, fields):
        """Column pairs of (header, vector). Keep insertion order reproducible."""
        fields = list(fields)
        self.r.shuffle(fields)
        assert len({len(v) for _, v in fields}) == 1
        self.put(sheet, x, y, [[k for k, _ in fields]] + list(zip(*(v for _, v in fields))))
        return {k: x+i for i, (k, _) in enumerate(fields)}

    def pair(self, left, right):
        """Adjacent report, reversed adjacent report, or a separate source sheet."""
        base, view = self.tab, self.tab
        x1, y1, y2 = self.x, self.y, self.r.randint(1, 3)
        if self.i % 3 == 2:
            view = self.r.choice(("Report", "Summary", "Check list"))
            if self.r.choice((True, False)):
                base = self.r.choice(("Raw data", "Daily log", "Source table"))
            x2 = self.r.randint(1, 3)
        else:
            gap = self.r.choice((1, 2))
            x1 = min(x1, 17 - left - right - gap)
            if self.r.randrange(2):
                x2 = x1 + left + gap
            else:
                x2, x1 = x1, x1 + right + gap
        return base, x1, y1, view, x2, y2

    def ask(self, train, held):
        return self.r.choice(held if self.held else train)

    def finish(self, sheet, x, y, question, formula, expected):
        w, h = len(expected[0]), len(expected)
        assert all(len(line) == w for line in expected)
        page = self.pages[sheet]
        for j in range(y, y+h):
            for i in range(x, x+w):
                assert page.get((i, j)) is None
                page[i, j] = None
        sheets = {}
        for name, entries in self.pages.items():
            right = max(i for i, j in entries)
            bottom = max(j for i, j in entries)
            if self.title and min(j for i, j in entries) > 1:
                entries[min(i for i, j in entries), 1] = self.title
            assert right <= 16 and bottom <= 50
            sheets[name] = [[entries.get((i, j)) for i in range(1, right+1)] for j in range(1, bottom+1)]
        target = cell(x, y) if w == h == 1 else span(x, y, w, h, lock="")
        return dict(sheets=sheets, answer_position=sheet+"!"+target, instruction=question,
                    formula=formula, expected=expected)


def sequence(b, kind):
    """One vector aligned down a column or across a row."""
    horizontal = b.i % 2 == 1
    n = b.r.randint(5, 11) if horizontal else b.n
    x, y, value = b.x, b.y, b.amount
    numbers = b.v.sample(range(3, 380), n)
    if kind == "running":
        numbers[b.v.randrange(1, n)] *= -1
    labels = b.v.sample(range(101, 999), n)
    parts = [("Ref", labels), (value, numbers), ("Result", [None]*n)]
    b.r.shuffle(parts)
    a = next(i for i, (name, _) in enumerate(parts) if name == value)
    z = next(i for i, (name, _) in enumerate(parts) if name == "Result")
    lines = [[name, *vals] for name, vals in parts]
    b.put(b.tab, x, y, lines if horizontal else zip(*lines))
    dx, dy = (1, 0) if horizontal else (0, 1)
    sx, sy = x + dx + dy*a, y + dy + dx*a
    tx, ty = x + dx + dy*z, y + dy + dx*z
    axis = "left to right" if horizontal else "top to bottom"
    start = 0
    if kind == "running":
        gold = list(accumulate(numbers))
        formula = "=SUM(" + cell(sx, sy, "xy") + ":" + cell(sx, sy) + ")"
        question = b.ask(
            (f"Can I get a running total for {value}, going from {axis}?",
             f"I need the cumulative {value.lower()} at every entry, reading from {axis}. Include the current figure."),
            (f"Starting at the first {value} figure, how much has accumulated through each entry? Work from {axis}.",
             f"Keep adding the numbers under {value} from {axis}. What's the total so far at each point?"))
    elif kind == "rolling":
        length = b.r.randint(2, 4)
        start = length - 1
        use_mean = b.i % 4 < 2
        windows = [numbers[i-start:i+1] for i in range(start, n)]
        gold = [sum(w)/length if use_mean else sum(w) for w in windows]
        formula = ("=AVERAGE(" if use_mean else "=SUM(") + span(
            sx, sy, 1+dx*start, 1+dy*start, lock="") + ")"
        stat = "average" if use_mean else "total"
        question = b.ask(
            (f"What's the moving {stat} for {value} over {length} entries? Go from {axis} and include the current entry.",
             f"Reading from {axis}, could you give me the {stat} of the most recent {length} {value} figures at each point?"),
            (f"For each {value} number, take it and the preceding {start} in order from {axis}. What's their {stat}?",
             f"How can I see the rolling {stat} of the last {length} figures for {value}, current one included? Read from {axis}."))
    else:
        gold = [v/sum(numbers) for v in numbers]
        formula = "=" + cell(sx, sy) + "/SUM(" + span(sx, sy, 1+dx*(n-1), 1+dy*(n-1)) + ")"
        question = b.ask(
            (f"What fraction of the full {value.lower()} does each entry account for? Use decimals between 0 and 1.",
             f"Divide every {value} figure by the grand total for {value}. Please leave the shares as fractions."),
            (f"What's each record's share of the overall {value.lower()}? I need the unrounded ratio.",
             f"Could you express each {value} number as a proportion of the sum of those numbers?"))
    return b.finish(b.tab, tx+dx*start, ty+dy*start, question, formula,
                    [gold] if horizontal else [[v] for v in gold])


def weighted(b):
    x, y, n = b.x, b.y, b.n
    rates, qty = b.v.sample(range(10, 350), n), b.v.sample(range(1, 90), n)
    columns = b.table(b.tab, x, y, [(b.group, b.v.choices(b.labels, k=n)), (b.qty, qty), (b.rate, rates)])
    if b.r.randrange(2):
        tx, ty = x+4, y+1
        b.put(b.tab, tx, y, [["Summary"]])
    else:
        tx, ty = columns[b.rate], y+n+1
    prices, weights = [span(columns[k], y+1, 1, n) for k in (b.rate, b.qty)]
    total = sum(v*q for v, q in zip(rates, qty))
    formula = f"=SUMPRODUCT({prices},{weights})"
    if b.i % 2:
        gold = total / sum(qty)
        formula += f"/SUM({weights})"
        question = b.ask(
            (f"What's the average {b.rate.lower()} weighted by {b.qty.lower()}?",
             f"Could you calculate a weighted mean of {b.rate}, with {b.qty} as the weights?"),
            (f"I'm looking for the overall {b.rate.lower()}. Give each row a weight equal to its {b.qty.lower()}.",
             f"How much is the average {b.rate.lower()} when each row contributes in proportion to {b.qty}?"))
    else:
        gold = total
        question = b.ask(
            (f"How much do we owe altogether? Multiply {b.qty} by {b.rate} on each line and add up the charges.",
             f"Can you give me a single total cost using the {b.qty.lower()} and the {b.rate.lower()} from each row?"),
            (f"At the listed {b.rate.lower()}, what would all the {b.qty.lower()} in this sheet cost together?",
             f"Each line costs {b.qty} times {b.rate}. What does that come to for the whole list?"))
    return b.finish(b.tab, tx, ty, question, formula, [[gold]])


def tier(b):
    base, x, y, view, tx, ty = b.pair(2, 4)
    levels = b.r.choice((3, 4, 5))
    n = max(levels+2, b.n)
    cutoffs = [0] + sorted(b.v.sample(range(3, 80), levels-1))
    prices = sorted(b.v.sample(range(2, 120), levels), reverse=True)
    b.put(base, x, y, [["From", b.rate]] + list(zip(cutoffs, prices)))
    edge = b.v.choice(cutoffs[1:])
    quantities = cutoffs[1:] + [edge-1, edge+1] + b.v.choices(range(1, 95), k=n-levels-1)
    b.v.shuffle(quantities)
    columns = b.table(view, tx, ty, [
        ("ID", b.v.sample(range(500, 999), n)), (b.qty, quantities),
        (b.group, b.v.choices(b.labels, k=n)), ("Due", [None]*n)])
    q = cell(columns[b.qty], ty+1)
    table = span(x, y+1, 2, levels, base if view != base else "")
    formula = f"=VLOOKUP({q},{table},2,1)"
    # The reference uses bisection over the breakpoints, not a worksheet lookup.
    gold = [prices[bisect_right(cutoffs, v)-1] for v in quantities]
    full = b.i % 2 == 1
    if full:
        formula += "*" + q
        gold = [a*v for a, v in zip(gold, quantities)]
    ask = "total cost for each line" if full else f"{b.rate.lower()} for each line"
    question = b.ask(
        (f"Each price starts at the quantity in From. What's the {ask} based on {b.qty}? One rate applies to the whole line.",
         f"Can you find the {ask}? Use the highest From value that does not exceed {b.qty}. Apply that rate to all units."),
        (f"The From column lists inclusive lower limits for {b.qty}. Under this schedule, what's the {ask}?",
         f"Pick the rate for the largest From threshold reached by {b.qty}. What is the {ask} at that rate?"))
    return b.finish(view, columns["Due"], ty+1, question, formula, [[g] for g in gold])


def matrix(b):
    h, w = b.r.randint(3, 5), b.r.randint(3, 5)
    paired = b.i % 2 == 0
    oh, ow = ((b.r.randint(1, 5), 1) if paired else (b.r.randint(2, h), b.r.randint(2, w)))
    base, x, y, view, tx, ty = b.pair(w+1, 3 if paired else ow+1)
    labels, months = b.v.sample(b.labels, h), b.v.sample(MONTHS, w)
    numbers = b.v.sample(range(11, 999), h*w)
    source = {(lab, m): numbers[i*w+j] for i, lab in enumerate(labels) for j, m in enumerate(months)}
    b.put(base, x, y, [[b.group, *months]] + [[lab] + [source[lab, m] for m in months] for lab in labels])
    sheet = base if base != view else ""
    block = span(x+1, y+1, w, h, sheet)
    vertical = span(x, y+1, 1, h, sheet)
    across = span(x+1, y, w, 1, sheet)
    if paired:
        lookup = b.v.sample(list(source), oh)
        columns = b.table(view, tx, ty, [(b.group, [k for k, _ in lookup]),
                                        ("Month", [m for _, m in lookup]), (b.amount, [None]*oh)])
        v, a = cell(columns[b.group], ty+1), cell(columns["Month"], ty+1)
        ox, oy = columns[b.amount], ty+1
        gold = [[source[k, m]] for k, m in lookup]
        question = b.ask(
            (f"How can I pull {b.amount} from the monthly grid for each requested {b.group.lower()} and month?",
             f"The big table has {b.group} down the side and months across the top. I need the value for each listed pair."),
            (f"Could you match both the {b.group.lower()} and Month in each request to the grid and return the figure where they meet?",
             f"I have a list of {b.group.lower()} and month pairs. What number does the source table give for each?"))
    else:
        ks = b.v.sample(labels, oh)
        ms = b.v.sample(months, ow)
        if ks == labels[:oh]:
            ks.reverse()
        if ms == months[:ow]:
            ms.reverse()
        b.put(view, tx, ty, [[b.group, *ms]] + [[k] for k in ks])
        ox, oy = tx+1, ty+1
        v, a = cell(tx, oy, "x"), cell(ox, ty, "y")
        gold = [[source[k, m] for m in ms] for k in ks]
        question = b.ask(
            (f"Can you rebuild the monthly table using the {b.group.lower()} names and months in the new order? Match both headings.",
             f"The new grid has rearranged rows and columns. Bring across the original values by {b.group.lower()} and month."),
            (f"Copy the correct monthly figures into my new report. Use each {b.group.lower()} label and each month at the top to find the original value.",
             f"Where a row in the empty grid names a {b.group.lower()}, pull its value for the month shown at the top from the filled grid."))
    formula = f"=INDEX({block},MATCH({v},{vertical},0),MATCH({a},{across},0))"
    return b.finish(view, ox, oy, question, formula, gold)


def pivot(b):
    h, w = (1, 1) if b.i % 4 == 0 else (b.r.randint(2, 4), b.r.randint(2, 4))
    base, x, y, view, tx, ty = b.pair(4, w+1)
    n = b.r.randint(12, 32)
    labs, months = b.v.sample(b.labels, max(h, 3)), b.v.sample(MONTHS, max(w, 3))
    ks, ms = b.v.sample(labs, h), b.v.sample(months, w)
    # Force repeated matches, a row-only match and a column-only match.
    first_count = b.r.sample(range(2, 8), 3)[b.version]
    pairs = [(ks[0], ms[0])]*first_count + [(ks[0], next(z for z in months if z != ms[0])),
                                          (next(z for z in labs if z != ks[0]), ms[0])]
    other = [(k, m) for k in labs for m in months if (k, m) != (ks[0], ms[0])]
    pairs.extend(b.v.choices(other, k=n-len(pairs)))
    b.v.shuffle(pairs)
    values = b.v.sample(range(1, 950), n)
    cols = b.table(base, x, y, [(b.group, [k for k, _ in pairs]), ("Month", [m for _, m in pairs]),
                                (b.amount, values), ("ID", b.v.sample(range(200, 990), n))])
    b.put(view, tx, ty, [[b.group, *ms]] + [[k] for k in ks])
    # Row counts are independent of money. Change the count across all three
    # inputs, even when the requested table contains just one intersection.
    count = (b.i // 2) % 2 == 0
    aggregate = Counter()
    for pair, amount in zip(pairs, values):
        aggregate[pair] += 1 if count else amount
    gold = [[aggregate[k, m] for m in ms] for k in ks]
    def field(name):
        return span(cols[name], y+1, 1, n, base if base != view else "")
    v, a = cell(tx, ty+1, "x"), cell(tx+1, ty, "y")
    args = f'{field(b.group)},{v},{field("Month")},{a}'
    formula = f"=COUNTIFS({args})" if count else f"=SUMIFS({field(b.amount)},{args})"
    quantity = "number of records" if count else f"total {b.amount.lower()}"
    question = b.ask(
        (f"I need a monthly breakdown by {b.group.lower()}. What's the {quantity} for each combination shown?",
         f"For the {b.group.lower()} on each row and month at the top, give me the {quantity}. Include all matching entries."),
        (f"Summarize the log by {b.group.lower()} and Month. Can you show the {quantity} at each intersection?",
         f"What is the {quantity} where both the {b.group.lower()} and Month match the report headings?"))
    return b.finish(view, tx+1, ty+1, question, formula, gold)


def grid(b):
    h, w = b.r.randint(2, 7), b.r.randint(2, 6)
    x, y = b.x, b.y
    qty, prices = b.v.sample(range(1, 35), h), b.v.sample(range(40, 350), w)
    discount = b.i % 2 == 1
    b.put(b.tab, x, y, [[("Discount %" if discount else b.qty), *prices]] + [[q] for q in qty])
    a, d = cell(x+1, y, "y"), cell(x, y+1, "x")
    if discount:
        formula = f"={a}*(1-{d}/100)"
        gold = [[price*(100-p)/100 for price in prices] for p in qty]
        question = b.ask(
            ("Prices run across the top. What price would I pay after each discount listed down the side? A discount of 5 means 5%.",
             "Could you show every discounted price? Original prices are across the top and the row labels are whole percentages."),
            ("What would each price along the top become if I took off the percentage in the first column? Treat 10 as ten percent.",
             "Apply each row's discount to every price in the headings. The discounts are numbers like 20 for 20%."))
    else:
        formula = f"={d}*{a}"
        gold = [[price*q for price in prices] for q in qty]
        question = b.ask(
            (f"What does each quantity of {b.qty.lower()} cost at each {b.rate.lower()} shown across the top?",
             f"Quantities run down the side and prices across the top. How much does each combination cost?"),
            (f"Can you work out every possible bill using the {b.qty.lower()} down the left and the {b.rate.lower()} above each column?",
             "Multiply the quantity at the start of each row by the price above each column. What are all the line totals?"))
    return b.finish(b.tab, x+1, y+1, question, formula, gold)


def row_formula(b, kind):
    x, y, n = b.x, b.y, max(7, b.n)
    records = [("ID", b.v.sample(range(1000, 9999), n)), (b.group, b.v.choices(b.labels, k=n)),
               ("Result", [None]*n)]
    target = b.y+1
    if kind == "duplicate":
        keys = b.v.sample(range(4000, 9999), 6)
        values = keys[:5] + b.v.choices(keys[:4], k=n-6) + [keys[-1]]
        values[b.version+1] = values[0]
        cols = b.table(b.tab, x, y, records + [("Batch", values)])
        key = cell(cols["Batch"], target)
        counts = Counter()
        gold = []
        if b.i % 2:
            for v in values:
                counts[v] += 1
                gold.append("Again" if counts[v] > 1 else "First")
            interval = cell(cols["Batch"], target, "xy")+":"+key
            formula = f'=IF(COUNTIF({interval},{key})>1,"Again","First")'
            question = b.ask(
                ("Can you mark the first appearance of each Batch as First and all later appearances as Again?",
                 "Read down the Batch column. If you've already seen a number, show Again. Otherwise show First."),
                ("Has the same Batch appeared in an earlier row? I want Again if so and First if this is its first occurrence.",
                 "For each batch number put First on its earliest row, then Again whenever that number returns."))
        else:
            counts.update(values)
            gold = [counts[v] for v in values]
            formula = f'=COUNTIF({span(cols["Batch"],target,1,n)},{key})'
            question = b.ask(
                ("How many times does each Batch occur in the entire list? Show the count against every row.",
                 "I'd like the total frequency of each Batch number beside every entry, including repeats."),
                ("For every row, count all records with the same Batch, including that row itself.",
                 "Looking at the full Batch column, how often does the number on each line appear?"))
    elif kind == "blank":
        numeric = b.i % 2 == 0
        if numeric:
            names = ("Actual", "Estimate")
            primary = b.v.sample(range(10, 300), n)
            backup = b.v.sample(range(310, 700), n)
            primary[(b.version+1) % 3] = 0
            question = b.ask(
                ("Use Actual if it's filled in, even if it's zero. Can you fall back to Estimate only for blank entries?",
                 "I need the Actual amount for each line. If it is missing, take Estimate instead. A recorded zero is valid."),
                ("Which amount should I use for each record? Prefer Actual over Estimate, treating zero as a real value.",
                 "Where Actual is empty, show Estimate. In all other cases return Actual, including 0."))
        else:
            names = ("Primary", "Backup")
            primary = ["p" + str(k) for k in b.v.sample(range(10, 300), n)]
            backup = ["b" + str(k) for k in b.v.sample(range(310, 700), n)]
            question = b.ask(
                ("Which contact should I use? Return Primary when available and Backup when Primary is blank.",
                 "Can you give me a single contact for each ID, using Backup only if Primary is empty?"),
                ("I need one contact per entry. Use the Primary code whenever it exists and the Backup code otherwise.",
                 "Could you fill any gaps in Primary from Backup and leave the existing Primary codes alone?"))
        primary[b.version] = None
        for j in b.v.sample(range(3, n), (n-3)//2):
            primary[j] = None
        cols = b.table(b.tab, x, y, records + [(names[0], primary), (names[1], backup)])
        a, d = [cell(cols[name], target) for name in names]
        formula = f"=IF(ISBLANK({a}),{d},{a})"
        gold = [v if v is not None else fallback for v, fallback in zip(primary, backup)]
    elif kind == "date":
        dates = [date(2019, 1, 1) + timedelta(days=d) for d in b.v.sample(range(2400), n)]
        dates[b.version] = date(2024, 2, 29)
        serials = [(d - EPOCH).days for d in dates]
        cols = b.table(b.tab, x, y, records + [("Posted", serials)])
        field = cell(cols["Posted"], target)
        fn, label, gold = (
            ("MONTH", "month number from 1 to 12", [d.month for d in dates]),
            ("YEAR", "four-digit year", [d.year for d in dates]),
            ("DAY", "day of the month", [d.day for d in dates]),
            ("WEEKDAY", "weekday number with Monday as 1 and Sunday as 7", [d.isoweekday() for d in dates]),
        )[b.i % 4]
        formula = f"=WEEKDAY({field},2)" if fn == "WEEKDAY" else f"={fn}({field})"
        question = b.ask(
            (f"Posted contains Excel date serials. Can I get the {label} for each posting?",
             f"I need the {label} from every entry in Posted. They are Excel serial dates."),
            (f"The numbers under Posted are Excel dates. How do I extract just the {label} for every record?",
             f"For each posting, what is the {label}? The Posted column shows Excel serial numbers."))
    elif kind == "text":
        if b.i % 3 == 0:
            sep1, sep2 = b.r.sample(("-", "/", ":", "_"), 2)
            gold = ["".join(b.v.choices(string.ascii_uppercase, k=b.v.randint(2, 5))) for _ in range(n)]
            codes = [str(b.v.randint(1, 999)) + sep1 + label + sep2 + str(b.v.randint(1, 99)) for label in gold]
            cols = b.table(b.tab, x, y, records + [("Code", codes)])
            ref = cell(cols["Code"], target)
            first, last = f'FIND("{sep1}",{ref})', f'FIND("{sep2}",{ref})'
            formula = f"=MID({ref},{first}+1,{last}-{first}-1)"
            question = b.ask(
                (f"From each Code, how can I extract the part between '{sep1}' and '{sep2}'?",
                 f"I need the letters between the '{sep1}' and '{sep2}' in each Code, excluding both separators."),
                (f"Could you keep just the middle field of Code? It starts after '{sep1}' and ends before '{sep2}'.",
                 f"Can I get the text inside each Code from just after '{sep1}' to just before '{sep2}'?"))
        elif b.i % 3 == 1:
            hosts = b.v.choices(b.labels, k=n)
            emails = ["u" + str(j) + "@" + host + ".net" for j, host in enumerate(hosts)]
            gold = [h.lower()+".net" for h in hosts]
            cols = b.table(b.tab, x, y, records + [("Email", emails)])
            ref = cell(cols["Email"], target)
            formula = f'=LOWER(RIGHT({ref},LEN({ref})-FIND("@",{ref})))'
            question = b.ask(
                ("Could you pull the domain from each Email in lowercase? I only need what follows the @.",
                 "I need the part after @ in each email address, all in lower case."),
                ("Show each email's domain in small letters. Leave out the user name and the @ sign.",
                 "Can you remove everything through the @ from Email and turn the rest into lowercase?"))
        else:
            names = ("Jane Nia Tia Hana Ian Will Ravi Sam" if b.held else "Ben Nora Adam May Lucy Omar Kai Eva").split()
            surnames = ("West Yang King Lee Wood Bird Bell" if b.held else "Ray Hunt Rao Fox Chen Dale Cole").split()
            given, family = b.v.choices(names, k=n), b.v.choices(surnames, k=n)
            cols = b.table(b.tab, x, y, records + [("First", given), ("Last", family)])
            a, d = cell(cols["First"], target), cell(cols["Last"], target)
            formula = f'=UPPER(LEFT({a},1)&LEFT({d},1))'
            gold = [a[0].upper() + d[0].upper() for a, d in zip(given, family)]
            question = b.ask(
                ("Can you give me each person's initials in capitals, first name then last name, without spaces?",
                 "I need two uppercase initials from First and Last in that order. No punctuation."),
                ("Build a two-letter code by joining the first letter of First to the first letter of Last. Use capitals.",
                 "Could you abbreviate every name to two capital letters, given name first, with no separator?"))
    else:
        raise ValueError(kind)
    return b.finish(b.tab, cols["Result"], target, question, formula, [[value] for value in gold])


def _book(seed, held, version, i, kind):
    b = Book(seed, held, version, i)
    if kind in ("running", "rolling", "share"):
        data = sequence(b, kind)
    elif kind in ("duplicate", "blank", "text", "date"):
        data = row_formula(b, kind)
    else:
        data = {"weighted": weighted, "tier": tier, "matrix": matrix, "pivot": pivot, "grid": grid}[kind](b)
    return dict(data, family=kind)


def _episode(seed, held, i, kind):
    books = [_book(seed, held, version, i, kind) for version in range(3)]
    if len({c.sha(b["expected"]) for b in books}) < 3:
        return None
    assert len({(b["instruction"], b["answer_position"], b["formula"]) for b in books}) == 1
    first = books[0]
    prompt = c.create_prompt(first["instruction"], first["sheets"], first["answer_position"])
    formula = first["formula"]
    if len((prompt + formula).encode("ascii")) > LIMIT:
        return None
    return dict(id=c.sha(prompt)[:20], prompt=prompt, family=kind, books=books, formula=formula)


def generate(held=False):
    """Shuffle each full round of 12. Prefixes 96, 384 and 960 stay balanced."""
    rng = Random(SEEDS[held])
    rows = []
    for i in range(8 if held else 320):
        for kind in rng.sample(FAMILIES, len(FAMILIES)):
            for _ in range(100):
                row = _episode(rng.getrandbits(63), held, i, kind)
                if row:
                    rows.append(row)
                    break
            else:
                raise RuntimeError(f"No valid draw at {kind}, round {i}")
    return rows



def _check_translation(row):
    """Check all fill directions, range bounds and accidental self-references."""
    from openpyxl.formula.tokenizer import Tokenizer

    books = row["books"]
    first = books[0]
    name, rg = first["answer_position"].split("!")
    x, y, x2, y2 = range_boundaries(rg)
    assert len(books) == 3 and len({c.sha(b["expected"]) for b in books}) == 3
    assert row["id"] == c.sha(row["prompt"])[:20]
    assert len((row["prompt"]+row["formula"]).encode("ascii")) <= LIMIT
    shape = {sheet: (len(grid[0]), len(grid)) for sheet, grid in first["sheets"].items()}
    assert len(shape) in (1, 2)
    for book in books:
        assert book["answer_position"] == first["answer_position"]
        assert book["instruction"] == first["instruction"] and book["formula"] == row["formula"]
        assert set(book["sheets"]) == set(shape)
        for tab, lines in book["sheets"].items():
            w, h = shape[tab]
            assert h == len(lines) and all(len(line) == w for line in lines)
        matrix = book["expected"]
        assert len(matrix) == y2-y+1 and all(len(line) == x2-x+1 for line in matrix)
        assert all(type(v) in (float, int, str) and v != "" for line in matrix for v in line)
        grid = book["sheets"][name]
        assert all(grid[j-1][i-1] is None for i in range(x, x2+1) for j in range(y, y2+1))
    refs = {sheet.casefold() for sheet in shape}
    translator = Translator(row["formula"], origin=cell(x, y))
    for j in range(y, y2+1):
        for i in range(x, x2+1):
            formula = translator.translate_formula(cell(i, j))
            calc.formula(formula, refs)
            for tok in Tokenizer(formula).items:
                if tok.type != "OPERAND" or tok.subtype != "RANGE":
                    continue
                sheet, bang, address = tok.value.rpartition("!")
                source = sheet.strip("'") if bang else name
                left, top, right, bottom = range_boundaries(address)
                assert 1 <= left <= right <= shape[source][0]
                assert 1 <= top <= bottom <= shape[source][1]
                if source == name:
                    assert right < x or left > x2 or bottom < y or top > y2


def metadata(rows):
    books = [r["books"][0] for r in rows]
    dims = [(len(b["expected"][0]), len(b["expected"])) for b in books]
    return dict(dataset=c.sha(rows), tasks=len(rows), books=3*len(rows),
                families=len({r["family"] for r in rows}), per_family=len(rows)//len(FAMILIES),
                cells=3*sum(w*h for w, h in dims),
                scalar=dims.count((1, 1)), horizontal=sum(w>1 and h==1 for w, h in dims),
                vertical=sum(w==1 and h>1 for w, h in dims), grids=sum(w>1 and h>1 for w, h in dims),
                multi_sheet=sum(len(b["sheets"]) > 1 for b in books),
                text=sum(type(b["expected"][0][0]) is str for b in books),
                distinct_questions=len({b["instruction"] for b in books}),
                distinct_formulas=len({r["formula"] for r in rows}),
                distinct_prompts=len({r["prompt"] for r in rows}),
                max_bytes=max(len((r["prompt"]+r["formula"]).encode("ascii")) for r in rows),
                max_formula_bytes=max(len(r["formula"].encode("ascii")) for r in rows))
