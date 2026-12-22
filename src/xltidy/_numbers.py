"""Find the numbers written in a text, and every way to read each one."""

import re
from dataclasses import dataclass
from functools import lru_cache

_SPACE = "[ \u00a0\u202f]"
_NUMBER = (
    rf"[0-9]{{1,3}}(?:{_SPACE}[0-9]{{3}})+(?:[.,][0-9]+)?(?![0-9])"  # 1 234,5
    r"|(?<![\w.,])[.,][0-9]+"  # .5
    r"|[0-9]+(?:[.,'’][0-9]+)*"  # 1,234.5
)
_CURRENCY = r"(?:[A-Z]{0,3}[$€£¥₡₲₩₹]|S/\.?|Bs\.?|[A-Z]{3}(?=\s))"
_MINUS = "-−–"
# A text that is only a number, maybe with a sign, a currency or a percent sign.
_ONLY_A_NUMBER = re.compile(
    rf"\s*(?P<a>[{_MINUS}(])?\s*{_CURRENCY}?\s*(?P<b>[{_MINUS}(])?\s*"
    rf"(?P<number>{_NUMBER})\s*(?P<percent>%)?\s*{_CURRENCY}?\s*(?P<c>[-−)])?\s*"
)
_NUMBERS = re.compile(_NUMBER)
_DATE_WITH_DOTS = re.compile(r"[0-9]{1,2}\.[0-9]{1,2}\.[0-9]{4}")
_YEAR = re.compile(r"[12][0-9]{3}")
# Excel keeps 15 digits. Longer texts are codes, and reading them is slow.
_MAX_LENGTH = 40


@dataclass(frozen=True, slots=True)
class Reading:
    number: int | float
    # The decimal mark that this reading assumes, if the text has any mark.
    mark: str | None = None
    # Whether the text can also be read with the other mark.
    is_ambiguous: bool = False
    lost_zeros: bool = False
    ignores_parentheses: bool = False


@dataclass(frozen=True, slots=True)
class NumberText:
    """A number inside a text. The position includes its sign."""

    start: int
    end: int
    readings: tuple[Reading, ...]


@lru_cache(maxsize=50_000)
def find_numbers(text: str) -> tuple[NumberText, ...]:
    # The pattern is slow with long texts, which are never only a number.
    only = _ONLY_A_NUMBER.fullmatch(text) if len(text) <= _MAX_LENGTH else None
    if only and not _DATE_WITH_DOTS.fullmatch(only["number"]):
        marks = (only["a"] or "", only["b"] or "", only["c"] or "")
        in_parentheses = "(" in marks and marks[2] == ")"
        is_negative = in_parentheses or any(m and m in _MINUS for m in marks)
        readings = _read(only["number"], is_negative, bool(only["percent"]))
        if in_parentheses and _YEAR.fullmatch(only["number"]):
            # Accountants write negatives like this, but (2024) can also be a year.
            readings += (Reading(int(only["number"]), ignores_parentheses=True),)
        digits = only["number"]
        if digits.isdigit() and digits.startswith("0") and len(digits) > 1:
            readings = tuple(
                Reading(reading.number, lost_zeros=True) for reading in readings
            )
        start, end = only.span("number")
        if is_negative and not any(r.ignores_parentheses for r in readings):
            # Without its sign it would be another number.
            start = min([start, *(only.start(name) for name in "ab" if only[name])])
            end = only.end("c") if only["c"] else end
        return (NumberText(start, end, readings),)

    found = []
    for match in _NUMBERS.finditer(text):
        start, end = match.span()
        if _DATE_WITH_DOTS.fullmatch(match[0]):
            for part in re.finditer("[0-9]+", match[0]):
                span = start + part.start(), start + part.end()
                found.append(NumberText(*span, (Reading(int(part[0])),)))
            continue
        is_negative = _has_sign(text, start)
        is_percent = text[end : end + 2].lstrip().startswith("%")
        readings = _read(match[0], is_negative, is_percent)
        found.append(NumberText(start - is_negative, end, readings))
    return tuple(found)


def read_number(text: str) -> tuple[Reading, ...]:
    """Return the ways to read a text that is only a number, or nothing."""
    if len(text) > _MAX_LENGTH or not _ONLY_A_NUMBER.fullmatch(text):
        return ()
    found = find_numbers(text)
    return found[0].readings if len(found) == 1 else ()


def _has_sign(text: str, start: int) -> bool:
    """Tell a negative number from a hyphen, as in 2023-2024 or A-5."""
    if start == 0 or text[start - 1] not in _MINUS:
        return False
    before = start - 2
    if before >= 0 and text[before].isalnum():
        return False
    while before >= 0 and text[before].isspace():
        before -= 1
    return before < 0 or not text[before].isdigit()


def _read(text: str, is_negative: bool, is_percent: bool) -> tuple[Reading, ...]:
    if len(text) > _MAX_LENGTH:
        return ()
    readings = []
    for number, mark, is_ambiguous in _read_marks(text):
        number = -number if is_negative else number
        readings.append(Reading(number, mark, is_ambiguous))
        if is_percent:
            readings.append(Reading(number / 100, mark, is_ambiguous))
    return tuple(readings)


def _read_marks(text: str) -> list[tuple[int | float, str | None, bool]]:
    """Return each number the text can be, with its decimal mark."""
    # Spaces and apostrophes only separate thousands.
    groups = re.split(r"[ \u00a0\u202f'’]", text)
    if len(groups) > 1:
        whole = re.match(r"[0-9]+", groups[-1])
        if len(whole[0]) != 3 or any(not g.isdigit() for g in groups[:-1]):
            return []
        if any(len(g) != 3 for g in groups[1:-1]) or len(groups[0]) > 3:
            return []
        text = "".join(groups)
        marks = re.findall("[.,]", text)
        if not marks:
            return [(int(text), None, False)]
        return [_with_decimals(text, marks[0])] if len(marks) == 1 else []

    marks = re.findall("[.,]", text)
    if not marks:
        return [(int(text), None, False)]
    last = marks[-1]
    other = "," if last == "." else "."
    if len(set(marks)) == 2:
        thousands, _, _ = text.rpartition(last)
        is_valid = marks.count(last) == 1 and _are_thousands(thousands, other)
        return [_with_decimals(text.replace(other, ""), last)] if is_valid else []
    if len(marks) > 1:
        if not _are_thousands(text, last):
            return []
        return [(int(text.replace(last, "")), other, False)]
    if not _are_thousands(text, last) or text.startswith("0"):
        return [_with_decimals(text, last)]
    number, mark, _ = _with_decimals(text, last)
    return [(number, mark, True), (int(text.replace(last, "")), other, True)]


def _with_decimals(text: str, mark: str) -> tuple[float, str, bool]:
    return float(text.replace(mark, ".")), mark, False


def _are_thousands(text: str, mark: str) -> bool:
    # Groups of two digits are used in India: 12,34,567.
    pattern = (
        rf"[0-9]{{1,3}}(?:{re.escape(mark)}[0-9]{{2,3}})*{re.escape(mark)}[0-9]{{3}}"
    )
    return re.fullmatch(pattern, text) is not None
