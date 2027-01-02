"""Find the dates and the periods that a text says."""

import re
import unicodedata
from dataclasses import dataclass, field
from datetime import date, datetime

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
_NUMBERED_MONTH = re.compile(
    r"(?<!\d)((?:19|20)[0-9]{2})[-/. ]?(0[1-9]|1[0-2])(?:[0-3][0-9])?(?!\d)"
)
_MONTH_FIRST = re.compile(r"(?<!\d)(0[1-9]|1[0-2])[-/. ]((?:19|20)[0-9]{2})(?!\d)")
_PERIOD = (
    rf"(?:[0-9]{{1,2}}(?:\s+de\s+|[\s./-]*))?{_MONTH}(?:[\s.'’/-]*[0-9]{{1,2}}(?!\d))?"
    r"|(?<!\d)[0-9]{1,4}[-/.][0-9]{1,2}[-/.](?:[0-9]{4}|[0-9]{1,2})(?!\d)"
    r"|(?<!\d)(?:19|20)[0-9]{2}(?!\d)"
)
_PERIODS = re.compile(
    rf"(?:{_PERIOD})(?:(?:[\s.,'’/–-]|del?\b|a\b|to\b)*(?:{_PERIOD}))*"
)
_SCHOOL_YEAR = re.compile(r"(?<!\d)((?:19|20)[0-9]{2})[-–/]([0-9]{2})(?![-–/]?\d)")
_COMPACT = re.compile(r"([12][0-9]{3})(0[1-9]|1[0-2])([0-3][0-9])?")
_YEAR_MONTH = re.compile(r"([12][0-9]{3})[-/.]([0-9]{1,2})")
_MONTH_YEAR = re.compile(r"([0-9]{1,2})[-/.]([12][0-9]{3})")


@dataclass(slots=True)
class _Parts:
    years: set[int] = field(default_factory=set)
    months: set[int] = field(default_factory=set)
    days: set[int] = field(default_factory=set)
    alone: int | None = None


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


def is_period(content: object) -> bool:
    if isinstance(content, date):
        return True
    if isinstance(content, int | float) and not isinstance(content, bool):
        return 1900 <= content <= 2100 and content == int(content)
    if not isinstance(content, str):
        return False
    text = simplify_letters(content)
    words = re.findall(r"[^\W\d_]+", text)
    if any(len(word) > 2 and word not in _MONTHS for word in words):
        return False
    return any(word in _MONTHS for word in words) or bool(_YEAR.search(text))


def simplify_letters(text: str) -> str:
    decomposed = unicodedata.normalize("NFD", text.casefold().strip())
    return "".join(c for c in decomposed if not unicodedata.combining(c))


def find_latest_year_month(text: str) -> tuple[int, int] | None:
    numbers = [(int(m[1]), int(m[2])) for m in _NUMBERED_MONTH.finditer(text)]
    numbers += [(int(m[2]), int(m[1])) for m in _MONTH_FIRST.finditer(text)]
    if numbers:
        return max(numbers)
    parts = _find_parts(text)
    years = [year for year in parts.years if 1900 <= year <= 2100]
    return (max(years), max(parts.months, default=0)) if years else None


def hide_periods(text: str) -> str:
    return _PERIODS.sub("#", simplify_letters(text))


def hide_years(text: str) -> str:
    return _YEAR.sub("#", shorten_school_years(text))


def shorten_school_years(text: str) -> str:
    def shorten(match: re.Match) -> str:
        is_next = (int(match[1]) + 1) % 100 == int(match[2])
        return match[1] if is_next else match[0]

    return _SCHOOL_YEAR.sub(shorten, text)


def as_plain_date(value: object) -> object:
    if isinstance(value, datetime) and value == datetime(*value.timetuple()[:3]):
        return value.date()
    return value
