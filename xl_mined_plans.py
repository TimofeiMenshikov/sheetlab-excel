"""Operation frequencies for the development partition."""
from collections import Counter
from copy import deepcopy
from functools import lru_cache
import json
import math
from pathlib import Path
import random
import re

import xl_plan_data as gen


ARMS = ("random384", "profile384")
POOL_SEED = 1412202617
DRAW_SEED = 1412202618
RECIPES = tuple(tuple(s.replace(" ", "_") for s in group) for group in gen.RECIPES)
FAMILIES = sum(RECIPES, ())
OPS = RECIPES[0]
# Each rule is binary per instruction. There is deliberately no fallback
# keyword for unsupported requests (e.g. formatting or drawing a chart).
RULES = {
    "keep": r"keep|retain|filters?|filtering|select (?:only|all rows)|rows? (?:where|whose)",
    "drop": r"remov(?:e|ing)|delet(?:e|ing)|drop|discard|exclude|eliminate",
    "sort": r"sort(?:ed|ing)?|order(?:ed)? by|ascending|descending|alphabetic(?:al|ally)?",
    "unique": r"de-?duplicat\w*|duplicates?|unique|distinct|first occurrence|last occurrence",
    "copy": r"cop(?:y|ied|ying)|paste|transfer|move|rearrange|reorder (?:the )?columns?",
    "group": r"group(?:ed|ing)? by|aggregate|count(?:ifs?)?|sum(?:ifs?)?|totals?|subtotals?|minimum|maximum",
    "join": r"join(?:ing)?|concat(?:enate)?|textjoin|(?:merge|combine) (?:the )?(?:text|strings?|columns?)",
    "split": r"split(?:ting)?|separate|text to columns?|delimit(?:er|ed)",
    "part": r"extract|substring|portion|first (?:word|part)|last (?:word|part)|before the|after the",
    "replace": r"replac(?:e|ing)|substitute|find and replace",
    "digits": r"digits?|numbers? only|only (?:the )?(?:numbers?|numeric)|numeric characters?",
    "transpose": r"transpos(?:e|ing)|rows? (?:in)?to columns?|columns? (?:in)?to rows?",
    "lookup": r"(?:v|h|x)?look ?up|matching|matches|match|retrieve|corresponding",
    "append": r"append(?:ing)?|add (?:the )?rows? (?:from|below)|(?:combine|merge|consolidate) (?:the )?(?:data|sheets?|tables?|worksheets?)",
    "upper": r"upper ?case|capital letters|all caps",
    "stack": r"stack(?:ing)?|flatten|(?:into|in) (?:a )?(?:one|single) column",
}
_PATTERNS = {op: re.compile(r"\b(?:" + pat + r")\b") for op, pat in RULES.items()}


def _dev_prefix(stream):
    """prompts.prepare puts the 96 dev items first. Stop decoding before test."""
    decoder = json.JSONDecoder()
    carry = ""
    for i in range(96):
        while True:
            start = carry.lstrip()
            marker = "[" if i == 0 else ","
            if start and not start.startswith(marker):
                raise ValueError("unexpected prompts.json layout")
            if start:
                tail = start[1:].lstrip()
                try:
                    row, end = decoder.raw_decode(tail)
                except json.JSONDecodeError:
                    pass
                else:
                    if row.get("split") != "dev":
                        raise ValueError("expected dev prefix")
                    yield row
                    carry = tail[end:]
                    break
            block = stream.read(4096)
            if not block or len(carry) > 100_000:
                raise ValueError("invalid or incomplete dev prefix")
            carry += block


def _signals(question):
    text = " ".join(question.casefold().split())
    # "Delete duplicates" is one deduplication request, not also a row filter.
    text = re.sub(r"\b(?:remove|delete|drop|eliminate) (?:all |the )?duplicates?\b", "unique", text)
    return tuple(op for op in OPS if _PATTERNS[op].search(text))


def _profile(rows):
    hits = []
    for row in rows:
        if row.get("split") != "dev" or row.get("kind") != "Sheet":
            continue
        _, start, rest = row["prompt"].partition("Task: ")
        question, end, _ = rest.partition("\nWorkbook preview:")
        if not (start and end and question.strip()):
            raise ValueError("cannot isolate a dev Sheet instruction")
        hits.append(_signals(question))
    if len(hits) != 36:
        raise ValueError("expected exactly 36 Sheet requests")
    return tuple(hits)



def stats():
    with Path("prompts.json").open(encoding="utf-8") as stream:
        counts=Counter(op for tags in _profile(_dev_prefix(stream)) for op in tags)
    return {"requests_by_operation": dict(counts)}
