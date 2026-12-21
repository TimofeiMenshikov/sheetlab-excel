"""Frozen instruction variants. Use an unmodified xl_plan.prompt result as input.

Compare the original with noexample to isolate the worked chain. The other
variants change information and length together, so compare them as whole
prompt designs. Use identical checkpoints, decoding parameters and tasks.
"""
if __package__:
    from .xl_plan import HELP
else:
    from xl_plan import HELP


_LEAD, _EXAMPLE, _COMMANDS = HELP.split("\n", 2)
if not (_LEAD.endswith(", e.g.") and _EXAMPLE.startswith("[[")):
    raise RuntimeError("xl_plan.HELP demonstration changed")

_NOEXAMPLE = _LEAD.removesuffix(", e.g.") + ".\n" + _COMMANDS
_COMPACT = """Reply only with JSON, 1-4 actions. Each is [op,source,...args]. Quote all strings. Example:
[["trim","."]]
Step 1 source: "." (target) or Sheet!B2:E (to last row). Use sheet columns. Later steps: "." only, columns restart at A. Prefix + to keep header. Final output must fit target.
Arguments after source, C=column letter, V=value or null:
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
_SEMANTIC = """Return only a JSON list of 1-4 actions. Each action lists its name, source, then arguments. Quote strings. Step 1 reads a range (Sheet!B2:E ends at the last row) or "." for target. Use actual sheet column letters. Later steps use "." for the previous result, columns from A. Prefix source with + to preserve the header. Final result must fit. Spare cells clear.
keep/drop retain/remove rows by column, test (= != > >= < <= contains starts ends), value (null means blank).
unique takes key column then first/last, keeping one row per key. sort takes column then asc/desc.
copy selects columns in order or all. group takes key column, sum/count/min/max, value column.
join takes separator then columns. split separates one column by a delimiter. part adds a field index (1 first, -1 last). explode splits a column into rows by separator.
replace changes old to new. fill sets blanks. down/up propagate values.
append adds rows from a range. lookup maps one column through a two-column range.
transpose swaps axes. stack reads rows into one column. trim normalizes spaces. upper/lower/title change case. digits/letters extract characters."""
_NONE = "Reply only with a JSON array of 1-4 actions. No Markdown or explanation."

_PREFIX = dict(noexample=_NOEXAMPLE, compact=_COMPACT, semantic=_SEMANTIC, none=_NONE)
STYLES = tuple(_PREFIX)
if any(len(prefix) + 1 > 1200 or "\nTask: " in prefix for prefix in _PREFIX.values()):
    raise RuntimeError("invalid instruction prefix")


def render(prompt: str, style: str) -> str:
    """Replace only the original instruction. Preserve the entire Task suffix."""
    if style not in _PREFIX:
        raise ValueError("unknown instruction style")
    if not prompt.startswith(HELP + "\nTask: "):
        raise ValueError("expected an unmodified xl_plan.prompt")
    return _PREFIX[style] + prompt[len(HELP):]
