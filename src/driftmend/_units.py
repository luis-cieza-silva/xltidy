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
_SCALES = {
    scale: re.compile(rf"(?i:(?<!\w)(?<!per )(?:{words})(?!\w))")
    for scale, words in _WORDS.items()
} | {-(10**3): re.compile(_THOUSANDS)}


_MARK = "\0"
_JOINTS = r"of |de |in |en |d['’]"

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
_UNIT_PLACE = re.compile(
    rf"(?i)(?:^|[(\[,:;–—-] ?|(?<!\w)(?:in|en|em) )(?:{_ANY_SCALE})(?!\w)"
)
_NEXT_TO_CURRENCY = re.compile(
    rf"(?i){_MARK} ?(?:{_JOINTS})?(?:{_CURRENCY})(?!\w)"
    rf"|(?<!\w)(?:{_CURRENCY}) ?{_MARK}"
)
_AMOUNT = re.compile(rf"(?<![\d.,])(?!(?:19|20)\d\d ?{_MARK})\d(?:[\d.,]*\d)? ?{_MARK}")


@cache
def find_scale(text: str) -> int | None:
    _, found = _take_scales(text)
    return found.pop() if len(found) == 1 else None


@cache
def find_unit_phrase(text: str) -> str | None:
    if find_unit_scale(text) is None:
        return None
    starts = [m.start() for scale in _SCALES.values() for m in scale.finditer(text)]
    return re.split(r"[)\].;:–—]", text[min(starts) :])[0].strip() if starts else None


def _take_scales(text: str) -> tuple[str, set[int]]:
    text = " ".join(text.replace(_MARK, " ").split())
    found = set()
    for scale, pattern in _SCALES.items():
        text, count = pattern.subn(_MARK, text)
        if count:
            found.add(abs(scale))
    return text, found


@cache
def find_unit_scale(text: str) -> int | None:
    scale = find_scale(text)
    if scale is None:
        return None
    plain = " ".join(text.split())
    marked, _ = _take_scales(text)
    is_unit = _UNIT_PLACE.search(plain) or _NEXT_TO_CURRENCY.search(marked)
    return scale if is_unit and not _AMOUNT.search(marked) else None
