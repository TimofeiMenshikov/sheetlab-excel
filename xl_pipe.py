"""Formula or JSON command format with the original prompt renderer."""
import argparse
from collections import Counter
import json
import re

import xl_plan

_OPS = frozenset(xl_plan.actions.ARITY) | {"copy", "join"}
_REF = re.compile(r"\+?(?:\.|(?:[A-Za-z_][A-Za-z0-9._-]*!)?[A-Za-z]{1,3}[1-9][0-9]{0,6}(?::[A-Za-z]{1,3}(?:[1-9][0-9]{0,6})?)?)")
_NUMBER = re.compile(r"-?(?:0|[1-9][0-9]*)(?:\.[0-9]+)?(?:[eE][+-]?[0-9]+)?")
_TESTS = ("=", "!=", "<", ">", "<=", ">=", "contains", "starts", "ends")
_DECODER = json.JSONDecoder()
_MAX_PIPE = 6 * (4 * 768 + 16)  # includes escaping U+0085, U+2028 and U+2029


def _json(value):
    return json.dumps(value, ensure_ascii=False, allow_nan=False, separators=(",", ":"))


def _quote(value):
    text = _json(value)
    for c in ("\x85", "\u2028", "\u2029"):
        text = text.replace(c, "\\u%04x" % ord(c))
    return text


def _bare(op, i, token):
    """Only unambiguous syntactic arguments may be bare. Text stays quoted."""
    if op in ("append", "lookup"):
        return bool(_REF.fullmatch(token))
    if i == 1:
        if op in ("keep", "drop"):
            return token in _TESTS
        if op == "unique":
            return token in ("first", "last")
        if op == "sort":
            return token in ("asc", "desc")
        if op == "group":
            return token in ("sum", "count", "min", "max")
    column = (op == "copy" or (op == "join" and i > 0) or
              (op == "group" and i in (0, 2)) or
              (i == 0 and op in ("keep", "drop", "unique", "sort", "explode")))
    return column and bool(xl_plan.actions.COLUMN.fullmatch(token))


def encode(text):
    """Convert either JSON plan form accepted by xl_plan.parse to one line."""
    steps = xl_plan.parse(text)
    first = steps[0][1]
    parts = [first if _REF.fullmatch(first) else _quote(first)]
    for k, (op, source, args) in enumerate(steps):
        cmd = ["+" + op if k and source == "+." else op]
        for i, v in enumerate(args):
            cmd.append(v if isinstance(v, str) and _bare(op, i, v) else _quote(v))
        parts.append(" ".join(cmd))
    return " | ".join(parts)


def _scan(text):
    """Split outside quoted JSON strings only. Keep the token type explicit."""
    if (type(text) is not str or not 1 <= len(text) <= _MAX_PIPE or
            any(c in text for c in "\r\n\v\f\x1c\x1d\x1e\x85\u2028\u2029")):
        raise ValueError("one line required")
    parts = [[]]
    i = 0
    while i < len(text):
        c = text[i]
        if c in " \t":
            i += 1
            continue
        if c == "|":
            if not parts[-1] or len(parts) >= 5:
                raise ValueError("step count")
            parts.append([])
            i += 1
            continue
        if len(parts[-1]) >= (1 if len(parts) == 1 else 35):
            raise ValueError("argument count")
        quoted = c == '"'
        if quoted:
            token, i = _DECODER.raw_decode(text, i)
            if i < len(text) and text[i] not in " \t|":
                raise ValueError("missing separator")
        else:
            start = i
            while i < len(text) and text[i] not in " \t|":
                if text[i] == '"':
                    raise ValueError("unexpected quote")
                i += 1
            token = text[start:i]
        parts[-1].append((token, quoted))
    if not parts[-1] or len(parts) < 2:
        raise ValueError("missing source or step")
    return parts


def _value(op, i, token, quoted):
    if quoted:
        return token
    if token == "null":
        return None
    if _NUMBER.fullmatch(token):
        return json.loads(token)
    if _bare(op, i, token):
        return token
    raise ValueError("expected a keyword, column, number, null or double-quoted string")


def decode(pipe):
    """Return canonical nested JSON. The existing parser remains authoritative."""
    first, *commands = _scan(pipe)
    origin, quoted = first[0]
    if not quoted and not _REF.fullmatch(origin):
        raise ValueError("invalid source")
    steps = []
    for k, cmd in enumerate(commands):
        op, quoted = cmd[0]
        if quoted:
            raise ValueError("quoted operation")
        source = "." if k else origin
        if k and op.startswith("+"):
            source, op = "+.", op[1:]
        if op not in _OPS:
            raise ValueError("unknown operation")
        args = [_value(op, i, *item) for i, item in enumerate(cmd[1:])]
        steps.append([op, source, *args])
    text = _json(steps)
    xl_plan.parse(text)
    return text


_EXAMPLE = '[["keep","Data!A2:C","B","=","Open"],["group",".","A","sum","C"],["sort",".","B","desc"]]'
_START = """Complete the Excel request. Return ONE line only, without explanation.
Calculation: one English formula beginning with = for the first target cell. Use commas and $ anchors. It fills down and across. Example:
=SUM(A2:A8)
Restructuring: use 1-4 actions. """
_GRAMMAR = {
    "clean": 'Return a JSON list of [op,source,...args]. Quote all strings. Later sources are ".". Prefix a source with + to keep its header.',
    "pipe": 'Return source | op args | op args. Use JSON quotes for text or complex ranges. Prefix the source or a later op with + to keep its header.',
}
_HELP = """First source: "." is target, Sheet!B2:E ends at last row. Use sheet columns. Later steps use previous output with columns from A. Final output must fit target.
Arguments (C=column, V=value, null=blank):
keep/drop C (= != > >= < <= contains starts ends) V
sort C asc/desc
unique C first/last
copy C... or all if omitted
group C sum/count/min/max C
join separator C C...
split separator
part separator index (1 first, -1 last)
replace old new
fill V
explode C separator
append/lookup range
No args: down up trim upper lower title digits letters transpose stack"""
HEADERS = {k: _START + v + " Example:\n" + (_EXAMPLE if k == "clean" else encode(_EXAMPLE))
           + "\n" + _HELP for k, v in _GRAMMAR.items()}


def convert(prompt, mode="pipe"):
    """Replace only the joint header. Preserve Task, preview, Target and Answer."""
    lead, sep, body = prompt.partition("\nTask: ")
    if (mode not in HEADERS or not lead or not sep or "\nWorkbook preview:\n" not in body
            or "\nTarget: " not in body or not body.endswith("\nAnswer:")):
        raise ValueError("expected joint prompt and pipe/clean mode")
    return HEADERS[mode] + sep + body
