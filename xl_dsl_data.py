"""Utilities for checking generated workbooks."""
import argparse
from collections import Counter, defaultdict
from functools import lru_cache
import math
import re

import xl_joint_view as j
import xl_plan
from xl_cases import put, sha, create_prompt

METHODS = ("manual", "nex", "cliagent", "blend")
TRAIN = 380
TOTAL = 480
GROUPS = ("P", "S")
INTRO = re.compile(r"[a-zA-Z ,.'?!-]{14,106}")


def _plans(mixed):
    assert [r["group"] for r in mixed] == j.schedule() and len(mixed) == 960
    selected = [r for r in mixed if r["group"] in GROUPS]
    assert len(selected) == TRAIN
    assert selected == [r for r in mixed if r["formula"].startswith("[")]
    assert Counter(r["group"] for r in selected) == dict(P=120, S=260)
    return selected


def _books(rows):
    return {sha(b["sheets"]) for r in rows for b in r["books"]}


def _parts(prompt):
    task = prompt.split("\nTask: ", 1)[1]
    question, rest = task.split("\nWorkbook preview:\n", 1)
    preview, _ = rest.rsplit("\nTarget: ", 1)
    return question, preview


def _normal(text):
    return sha(" ".join(text.casefold().split()))
