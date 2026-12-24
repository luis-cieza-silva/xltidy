"""Find in a text whether its figures are in thousands, millions or billions."""

import re
from functools import cache

# The largest go first, because "miles de millones" also has the words of the others.
_WORDS = {
    10**9: r"thousand millions?|billions?|miles de millones|mil millones"
    r"|mil milh(?:ões|oes)|bilh(?:ão|ões|ao|oes)|milliards?|milliarden",
    10**6: r"millions?|millones|milh(?:ão|ões|ao|oes)|millionen",
    10**3: r"thousands?|miles de|en miles|milhares|milliers|tausend",
}
# In English, "miles" is a distance, so alone it says nothing. Next to a currency, as
# in "Miles US$", "S/ miles" or "R$ mil", it is a unit.
_THOUSANDS = (
    r"(?<!\w)(?i:miles)(?= (?:[A-Z]{0,3}[$€£/]|[A-Z]{3}(?!\w)))"
    r"|(?:(?<=[$€£/])|(?<=[$€£/] ))(?i:mil|miles)(?!\w)"
)
# "Per thousand people" is a rate, and not the unit of a large figure.
_SCALES = {
    scale: re.compile(rf"(?i:(?<!\w)(?<!per )(?:{words})(?!\w))")
    for scale, words in _WORDS.items()
} | {-(10**3): re.compile(_THOUSANDS)}

_MARK = "\0"
_JOINTS = r"of |de |in |en |d['’]"


@cache
def find_scale(text: str) -> int | None:
    """Return 1000 for "Thousands of dollars", or None if there is not only one."""
    _, found = _take_scales(text)
    return found.pop() if len(found) == 1 else None


@cache
def is_title_with_unit(text: str, unit: str) -> bool:
    """Tell whether a text such as "Sales (Thousands of US$)" has more than its unit.

    The unit has to be next to the scale, so "Sales" is not the unit of that text.
    """
    rest = _take_unit(text, unit)
    return rest is not None and any(c.isalpha() for c in rest)


@cache
def is_unit_of(unit: str, text: str) -> bool:
    """Tell whether a text such as "Thousands of soles" has that unit, "soles"."""
    return any(c.isalnum() for c in unit) and _take_unit(text, unit) is not None


def _take_unit(text: str, unit: str) -> str | None:
    """Return the text without its scale and its unit, or None if it is not there."""
    text, _ = _take_scales(text)
    unit = re.escape(" ".join(unit.split()))
    pattern = (
        rf"{_MARK} ?(?:{_JOINTS})?{unit}(?!\w)|(?<!\w){unit} ?(?:{_JOINTS})?{_MARK}"
    )
    rest, count = re.subn(pattern, " ", text, flags=re.IGNORECASE)
    return rest if count else None


def _take_scales(text: str) -> tuple[str, set[int]]:
    """Replace the words of the scale by a mark, and return the scales."""
    text = " ".join(text.replace(_MARK, " ").split())
    found = set()
    for scale, pattern in _SCALES.items():
        text, count = pattern.subn(_MARK, text)
        if count:
            found.add(abs(scale))
    return text, found


@cache
def find_scale_of_name(name: str) -> int | None:
    """Do the same for the name of a column, such as `value_thousands_usd`."""
    text = name.replace("_", " ")
    # A distance ends there, as in `distance_miles`, or goes on with "per".
    text = re.sub(r"(?i)(?<!\w)miles (?!de |per )(?=\w)", "miles de ", text)
    return find_scale(text)
