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

SCALES = tuple(_WORDS)

_MARK = "\0"
_JOINTS = r"of |de |in |en |d['’]"

# Other ways to write the same currency. "$" can also be a peso.
_CURRENCIES = (
    frozenset("us$ usd $ dollar dollars dólar dólares dolar dolares".split()),
    frozenset("$ peso pesos".split()),
    frozenset("s/ s/. pen sol soles".split()),
    frozenset("€ eur euro euros".split()),
    frozenset("r$ brl real reais".split()),
    frozenset("£ gbp".split()),
)
_CURRENCY = "|".join(
    re.escape(name)
    for name in sorted(frozenset().union(*_CURRENCIES), key=len, reverse=True)
)
_ANY_SCALE = "|".join(_WORDS.values()) + "|miles|mil"
# Where a unit is: alone, in parentheses, after a comma, after "in" or next to a
# currency. "Cities of more than 2 million people" has none.
_UNIT_PLACE = re.compile(
    rf"(?i)(?:^|[(\[,:;–—-] ?|(?<!\w)(?:in|en|em) )(?:{_ANY_SCALE})(?!\w)"
)
_NEXT_TO_CURRENCY = re.compile(
    rf"(?i){_MARK} ?(?:{_JOINTS})?(?:{_CURRENCY})(?!\w)"
    rf"|(?<!\w)(?:{_CURRENCY}) ?{_MARK}"
)
# An amount, as in "income over 3 million dollars". A year can be before a unit.
_AMOUNT = re.compile(rf"(?<![\d.,])(?!(?:19|20)\d\d ?{_MARK})\d[\d.,]* ?{_MARK}")
# They say a scale only if they are alone, or in the name of a column.
_SHORT_SCALES = {
    10**3: frozenset("miles mil k".split()),
    10**6: frozenset("millón millon mm mln mill".split()),
    10**9: frozenset("bn".split()),
}
_PERCENTAGE = re.compile(
    r"(?i)%|(?<!\w)(?:percent(?:age)?s?|per cent|porcentajes?|porcentual(?:es)?"
    r"|por ?ciento|porcentage[mn]s?|percentua(?:l|is)|pourcentages?|prozent)(?!\w)"
)


@cache
def find_scale(text: str) -> int | None:
    """Return 1000 for "Thousands of dollars", or None if there is not only one."""
    _, found = _take_scales(text)
    return found.pop() if len(found) == 1 else None


@cache
def find_unit_phrase(text: str) -> str | None:
    """Return "miles de soles" for "Ventas (En miles de soles)", or None."""
    if find_unit_scale(text) is None:
        return None
    starts = [m.start() for scale in _SCALES.values() for m in scale.finditer(text)]
    return re.split(r"[)\].;:–—]", text[min(starts) :])[0].strip() if starts else None


@cache
def is_title_with_unit(text: str, unit: str) -> bool:
    """Tell whether a text such as "Sales (Thousands of US$)" has more than its unit.

    The unit has to be next to the scale, so "Sales" is not the unit of that text.
    """
    rest = _take_unit(text, unit)
    return rest is not None and any(c.isalpha() for c in rest)


@cache
def is_unit_of(unit: str, text: str) -> bool:
    """Tell whether a text such as "Thousands of soles" has that unit, "soles".

    A currency can have another of its names, such as "usd" for "US$".
    """
    name = unit.strip().casefold()
    same = {unit}.union(*(names for names in _CURRENCIES if name in names))
    return any(c.isalnum() for c in unit) and any(
        _take_unit(text, other) is not None for other in same
    )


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


@cache
def find_unit_scale(text: str) -> int | None:
    """Return the scale of a text that says the unit of some figures.

    A title can have the same words and say something else, as in "Cities of more than
    2 million people".
    """
    scale = find_scale(text)
    if scale is None:
        return None
    plain = " ".join(text.split())
    marked, _ = _take_scales(text)
    is_unit = _UNIT_PLACE.search(plain) or _NEXT_TO_CURRENCY.search(marked)
    return scale if is_unit and not _AMOUNT.search(marked) else None


@cache
def is_percentage(text: str) -> bool:
    """Tell whether a text such as "(Percentage of GDP)" says that unit."""
    return bool(_PERCENTAGE.search(text))


@cache
def says_scale(text: str, scale: int) -> bool:
    """Tell whether a label has a scale: "Thousands of soles", or only "Miles"."""
    words = text.casefold().split()
    return scale in _take_scales(text)[1] or (
        len(words) <= 2 and not _SHORT_SCALES[scale].isdisjoint(words)
    )


@cache
def name_says_scale(name: str, scale: int) -> bool:
    """Do the same for the name of a table or a column, such as `valor_miles`."""
    words = name.casefold().split("_")
    return find_scale_of_name(name) == scale or not _SHORT_SCALES[scale].isdisjoint(
        words
    )
