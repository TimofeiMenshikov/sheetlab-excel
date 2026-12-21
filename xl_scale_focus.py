"""Original layout sampling, in-place editing quotas and command replacement."""
import argparse
from collections import Counter
from functools import lru_cache
import random

from openpyxl.utils import range_boundaries
import xl_dsl_data as dsl
import xl_dsl_inplace as ip
import xl_joint_view as j
import xl_plan
import xl_plan_data as base
import xl_scale_data as scale
from xl_cases import create_prompt, sha

SEED = 1512202677
GROUPS = ("P", "S")
NAMES = ("cmdfocus", "mixfocus")
# Total 200 new tasks of each depth. P uses only original P-family chains.
BATCH = {"P": (15, 13, 4, 0), "S": (10, 12, 21, 25)}
EXPECTED = {"cmd": {96: 38, 384: 154, 480: 192, 960: 384, 1000: 400, 2000: 800},
            "mix": {96: 15, 384: 61, 480: 76, 960: 152, 1000: 160, 2000: 320}}
HINTS = (
    "Keep the result within {box} ({size}).",
    "The available space is {size}, starting at {corner}.",
    "Please use the existing {size} in {box}.",
    "There's room for {size} from {corner}.",
)


def _mask(group):
    """Select ranks within each group, not absolute positions in a batch."""
    # The endpoints include the same-group counts at the requested prefixes
    # of BOTH schedules. At 384 the command prefix has 121 P and 263 S;
    # the mixed prefix has 48 P and 104 S. Round total replacement counts
    # to the nearest integer, assigning the odd extra command to P.
    n = 2*scale.QUOTAS["cmd"][group]
    checkpoints = ((12, 30, 48, 60, 120, 121, 125, 152, 250, 307, 320, 640) if group == "P"
                   else (26, 66, 104, 130, 260, 263, 275, 328, 550, 653, 680, 1360))
    rng = random.Random(SEED + (1 if group == "P" else 2))
    selected = set()
    start = 0
    for end in sorted(set(checkpoints).union(range(20, n+1, 20))):
        wanted = (2*end + (3 if group == "P" else 2)) // 5
        selected.update(rng.sample(range(start, end), wanted-len(selected)))
        start = end
    assert len(selected) == sum(BATCH[group])*8 and start == n
    return selected


def _design(group):
    """Cycle through all 48 families, balancing depth and header variants."""
    ordinary = {recipe for block in base.RECIPES for recipe in block}
    choices = [[name for name in block if (name in ordinary) == (group == "P")]
               for block in ip.RECIPES]
    rng = random.Random(SEED + (11 if group == "P" else 12))
    count = Counter()
    queues = [[] for _ in range(4)]
    for _ in range(8):
        batch = []
        for depth, number in enumerate(BATCH[group]):
            for _ in range(number):
                if not queues[depth]:
                    queues[depth] = rng.sample(choices[depth], len(choices[depth]))
                name = queues[depth].pop()
                occurrence = count[name]
                count[name] += 1
                header = (name in ip.BOTH_HEADER or
                          (name not in ip.NO_HEADER and bool(occurrence % 2)))
                batch.append((name, header, occurrence))
        rng.shuffle(batch)
        yield from batch


def _hint(index, position):
    """The hint uses only the target already given to the student."""
    box = position.rsplit("!", 1)[1]
    x, y, xx, yy = range_boundaries(box)
    h, w = yy-y+1, xx-x+1
    size = f"{h} rows and {w} column" + ("s" if w != 1 else "")
    return HINTS[index % len(HINTS)].format(box=box, size=size, corner=box.split(":")[0])


def _adapt(row, group, hint_index):
    books = row["books"]
    b = books[0]
    q, position = b["instruction"], b["answer_position"]
    x, y, xx, yy = range_boundaries(position.rsplit("!", 1)[1])
    assert len(books) == 3 and len({sha(t["expected"]) for t in books}) == 3
    assert all(t["answer_position"] == position and t["instruction"] == q
               and len(t["expected"]) == yy-y+1
               and all(len(line) == xx-x+1 for line in t["expected"]) for t in books)
    assert all(source in (".", "+.") for _, source, _ in xl_plan.parse(row["formula"]))
    if hint_index is not None:
        q += " " + _hint(hint_index, position)
        books = [dict(t, instruction=q) for t in books]
    original = xl_plan.prompt(create_prompt(q, b["sheets"], position))
    raw = dict(id=sha(original)[:20], books=books, family=row["family"], prompt=original,
               formula=row["formula"])
    out = j.adapt(raw, group)
    assert dsl._parts(out["prompt"])[0] == " ".join(q.split())
    if hint_index is None:
        assert out == dict(row, group=group)
    return out


@lru_cache(maxsize=1)
def _fresh():
    pools = {k: [] for k in GROUPS}
    seen, inputs, hints = set(), set(), set()
    for i, group in enumerate(GROUPS):
        rng = random.Random(SEED + 20+i)
        # One spatial reminder per pair, in random order independent of the
        # operation, its outcome and the preview contents.
        cues = random.Random(SEED + 30+i)
        for t, (recipe, header, occurrence) in enumerate(_design(group)):
            if not t % 2:
                side = cues.randrange(2)
            index = cues.randrange(len(HINTS)) if t % 2 == side else None
            raw = ip._episode(rng, recipe, header, occurrence, seen, inputs)
            row = _adapt(raw, group, index)
            if index is not None:
                hints.add(row["id"])
            pools[group].append(row)
    all_new = pools["P"] + pools["S"]
    assert len(pools["P"]) == 256 and len(pools["S"]) == 544
    assert len({r["family"] for r in all_new}) == 48
    assert Counter(len(j.actions(r)) for r in all_new) == {1: 200, 2: 200, 3: 200, 4: 200}
    assert len({r["id"] for r in all_new}) == len({r["origin"] for r in all_new}) == 800
    assert len(hints) == 400 and len(inputs) == 2400
    return pools, hints


def _commands(source):
    pools, hints = _fresh()
    masks = {k: _mask(k) for k in GROUPS}
    next_row = {k: iter(pools[k]) for k in GROUPS}
    used = Counter()
    rows, additional = [], []
    for r in source:
        k = r["group"]
        if used[k] in masks[k]:
            r = next(next_row[k])
            additional.append(r)
        rows.append(r)
        used[k] += 1
    assert len(additional) == 800 and all(next(it, None) is None for it in next_row.values())
    assert sum(a == b for a, b in zip(source, rows, strict=True)) == 1200
    assert not dsl._books(additional).intersection(dsl._books(source))
    return rows, additional, hints


def _mixed(source, commands, fresh):
    """Keep exact formula positions. Match the first K command rows by group."""
    it = {k: iter([r for r in commands if r["group"] == k]) for k in GROUPS}
    rows, additional = [], []
    selected = {r["id"] for r in fresh}
    for r in source:
        if r["group"] in GROUPS:
            r = next(it[r["group"]])
            if r["id"] in selected:
                additional.append(r)
        rows.append(r)
    formulas = [i for i, src in enumerate(source) if src["group"] not in GROUPS]
    assert len(formulas) == 1200 and all(rows[i] == source[i] for i in formulas)
    assert len(additional) == 320
    assert [r for r in rows if r["group"] in GROUPS][:380] == commands[:380]
    return rows, additional
