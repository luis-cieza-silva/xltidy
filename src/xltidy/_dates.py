"""Decide whether a date is written in one or several texts."""

import calendar
import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime

# In English, Spanish and Portuguese. Three letters are enough for most names.
_MONTHS = {
    name: number
    for number, names in enumerate(
        (
            "jan january ene enero janeiro",
            "feb february febrero fev fevereiro",
            "mar march marzo marco",
            "apr april abr abril",
            "may mayo mai maio",
            "jun june junio junho",
            "jul july julio julho",
            "aug august ago agosto",
            "sep sept september septiembre setiembre set setembro",
            "oct october octubre out outubro",
            "nov november noviembre novembro",
            "dec december dic diciembre dez dezembro",
        ),
        start=1,
    )
    for name in names.split()
}
_MONTH = (
    rf"(?<![^\W\d_])({'|'.join(sorted(_MONTHS, key=len, reverse=True))})(?![^\W\d_])"
)
_MONTH_NAME = re.compile(_MONTH)
_DAY_NEAR_MONTH = re.compile(
    rf"(?<!\d)([0-9]{{1,2}})(?:\s+de\s+|[\s./-]*){_MONTH}"
    rf"|{_MONTH}\.?\s+([0-9]{{1,2}})(?:st|nd|rd|th)?,?\s+[0-9]{{4}}"
)
_SHORT_YEAR = re.compile(rf"{_MONTH}[\s.'’/-]*([0-9]{{2}})(?!\d)")
_YEAR = re.compile(r"(?<!\d)([12][0-9]{3})(?!\d)")
_FULL_DATE = re.compile(
    r"(?<!\d)([0-9]{1,4})([-/.])([0-9]{1,2})\2([0-9]{4}|[0-9]{1,2})(?!\d)"
)
# 2024-05, 202405 and 2024-05-31, inside of a longer text. Then 05-2024.
_NUMBERED_MONTH = re.compile(
    r"(?<!\d)((?:19|20)[0-9]{2})[-/. ]?(0[1-9]|1[0-2])(?:[0-3][0-9])?(?!\d)"
)
_MONTH_FIRST = re.compile(r"(?<!\d)(0[1-9]|1[0-2])[-/. ]((?:19|20)[0-9]{2})(?!\d)")
# Several together are one: "31 de diciembre de 2024", "Jan-Mar 25".
_PERIOD = (
    rf"(?:[0-9]{{1,2}}(?:\s+de\s+|[\s./-]*))?{_MONTH}(?:[\s.'’/-]*[0-9]{{1,2}}(?!\d))?"
    r"|(?<!\d)[0-9]{1,4}[-/.][0-9]{1,2}[-/.](?:[0-9]{4}|[0-9]{1,2})(?!\d)"
    r"|(?<!\d)(?:19|20)[0-9]{2}(?!\d)"
)
_PERIODS = re.compile(
    rf"(?:{_PERIOD})(?:(?:[\s.,'’/–-]|del?\b|a\b|to\b)*(?:{_PERIOD}))*"
)
_COMPACT = re.compile(r"([12][0-9]{3})(0[1-9]|1[0-2])([0-3][0-9])?")
_YEAR_MONTH = re.compile(r"([12][0-9]{3})[-/.]([0-9]{1,2})")
_MONTH_YEAR = re.compile(r"([0-9]{1,2})[-/.]([12][0-9]{3})")


@dataclass(frozen=True, slots=True)
class DateReading:
    # "day" or "month" if the text starts with one of them, as in 03/04/2024.
    first: str | None = None
    is_ambiguous: bool = False


@dataclass(slots=True)
class _Parts:
    years: set[int] = field(default_factory=set)
    months: set[int] = field(default_factory=set)
    days: set[int] = field(default_factory=set)
    # A text that is only a small number: a month or a day.
    alone: int | None = None


def find_date(value: date, contents: list) -> DateReading | None:
    """Return how the texts say that date, or None if they do not."""
    if len(contents) == 1 and isinstance(contents[0], str):
        text = contents[0]
        full_dates = _FULL_DATE.findall(text)
        if full_dates:
            return _find_full_date(value, full_dates)
    parts = [_find_parts(content) for content in contents]
    return DateReading() if _add_up(value, parts) else None


def _find_full_date(value: date, found: list[tuple]) -> DateReading | None:
    best = None
    for first, _, second, last in found:
        if len(first) == 4:
            if (int(first), int(second), int(last)) == (
                value.year,
                value.month,
                value.day,
            ):
                return DateReading()
            continue
        years = {int(last)} if len(last) == 4 else {1900 + int(last), 2000 + int(last)}
        if len(first) > 2 or value.year not in years:
            continue
        a, b = int(first), int(second)
        is_ambiguous = a <= 12 and b <= 12 and a != b
        if (value.day, value.month) == (a, b):
            best = DateReading("day" if a != b else None, is_ambiguous)
        elif (value.month, value.day) == (a, b):
            best = DateReading("month", is_ambiguous)
        if best and not is_ambiguous:
            return best
    return best


def _find_parts(content: object) -> _Parts:
    if isinstance(content, date):
        return _Parts({content.year}, {content.month}, {content.day})
    text = simplify_letters(str(content))
    if re.fullmatch("[0-9]{1,2}", text) and 1 <= int(text) <= 31:
        return _Parts(alone=int(text))
    if match := _COMPACT.fullmatch(text):
        year, month, day = match.groups()
        return _Parts({int(year)}, {int(month)}, {int(day)} if day else set())
    if match := _YEAR_MONTH.fullmatch(text):
        return _Parts({int(match[1])}, {int(match[2])})
    if match := _MONTH_YEAR.fullmatch(text):
        return _Parts({int(match[2])}, {int(match[1])})
    parts = _Parts(
        {int(year) for year in _YEAR.findall(text)},
        {_MONTHS[name] for name in _MONTH_NAME.findall(text)},
        {int(m[1] or m[4]) for m in _DAY_NEAR_MONTH.finditer(text)},
    )
    if not parts.years:
        for match in _SHORT_YEAR.finditer(text):
            parts.years |= {1900 + int(match[2]), 2000 + int(match[2])}
            parts.days.discard(int(match[2]))
    return parts


def _add_up(value: date, parts: list[_Parts]) -> bool:
    """Tell whether the parts give the date, and every part is needed."""
    months = set().union(*(p.months for p in parts))
    days = set().union(*(p.days for p in parts))
    alone = [p.alone for p in parts if p.alone is not None]
    if not any(value.year in p.years for p in parts):
        return False
    has_month = bool(months or alone)
    if months and value.month not in months:
        return False
    if not months and alone:
        if value.month not in alone:
            return False
        alone.remove(value.month)
    if days or alone:
        if value.day not in days and value.day not in alone:
            return False
    elif has_month:
        # Without a day, only the first and the last one are not invented.
        last = calendar.monthrange(value.year, value.month)[1]
        if value.day not in (1, last):
            return False
    elif (value.month, value.day) not in ((1, 1), (12, 31)):
        return False
    return all(
        value.year in p.years
        or value.month in p.months
        or value.day in p.days
        or p.alone in (value.month, value.day)
        for p in parts
    )


def is_period(content: object) -> bool:
    """Tell whether a header is only a period: 2024, "Apr P/" or "Jan-Mar 25"."""
    if isinstance(content, date):
        return True
    if isinstance(content, int | float) and not isinstance(content, bool):
        return 1900 <= content <= 2100 and content == int(content)
    if not isinstance(content, str):
        return False
    text = simplify_letters(content)
    words = re.findall(r"[^\W\d_]+", text)
    # "Growth 2024" is another figure. Short words are marks, or a preposition.
    if any(len(word) > 2 and word not in _MONTHS for word in words):
        return False
    return any(word in _MONTHS for word in words) or bool(_YEAR.search(text))


def simplify_letters(text: str) -> str:
    """Remove accents and capital letters: março is marco."""
    decomposed = unicodedata.normalize("NFD", text.casefold().strip())
    return "".join(c for c in decomposed if not unicodedata.combining(c))


def find_latest_year_month(text: str) -> tuple[int, int] | None:
    """Return the last year of a text and its month, or 0 if it does not say it."""
    numbers = [(int(m[1]), int(m[2])) for m in _NUMBERED_MONTH.finditer(text)]
    numbers += [(int(m[2]), int(m[1])) for m in _MONTH_FIRST.finditer(text)]
    if numbers:
        return max(numbers)
    parts = _find_parts(text)
    years = [year for year in parts.years if 1900 <= year <= 2100]
    return (max(years), max(parts.months, default=0)) if years else None


def hide_periods(text: str) -> str:
    """Return the text without accents or capital letters, and "#" for each period."""
    return _PERIODS.sub("#", simplify_letters(text))


def as_plain_date(value: object) -> object:
    """Return a date if the value is a datetime at midnight."""
    if isinstance(value, datetime) and value == datetime(*value.timetuple()[:3]):
        return value.date()
    return value
