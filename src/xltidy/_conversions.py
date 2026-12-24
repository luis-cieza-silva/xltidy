"""Decide whether a value can be obtained from its cells with an allowed change."""

import math
import re
import unicodedata
from collections import Counter
from collections.abc import Iterable
from dataclasses import dataclass
from datetime import date, datetime, time
from functools import lru_cache
from typing import Literal

from xltidy._dates import as_plain_date, find_date
from xltidy._numbers import find_numbers
from xltidy._shared import find_divisor, is_percent_format
from xltidy.book import CellValue

# How the publisher writes that a figure does not exist.
_MARKS = frozenset(
    "- -- --- – — . .. ... … * n.d. n.d nd n/d n.a. n.a na n/a".split()
    + "s.d. s/d s.i. s/i".split()
)
_TOKENS = re.compile(r"[^\W\d_]+|[0-9]+(?:[.,][0-9]+)*")
_ZEROS_FORMAT = re.compile(r"(0+)(?:\.(0+))?")
# Only the noise of dividing or multiplying, so a rounded number is different.
_NOISE = 1e-15


@dataclass(frozen=True, slots=True)
class Source:
    """What a value cites: the content of a cell, or the name of a sheet or file."""

    content: CellValue
    number_format: str = "General"


@dataclass(frozen=True, slots=True)
class Match:
    """How the value was obtained, for what only the whole column can decide."""

    # Whether the number is the saved one or the one that Excel shows, if they differ.
    scale: Literal["saved", "shown"] | None = None
    # What Excel does before showing the number, such as "divided by 1,000".
    change: str = ""
    # What Excel divides the number by before showing it.
    divisor: int = 1
    # The decimal mark, or "day" or "month" for the first part of a date.
    reading: str | None = None
    is_ambiguous: bool = False
    lost_zeros: bool = False
    ignores_parentheses: bool = False


def is_blank(content: CellValue) -> bool:
    return content is None or (isinstance(content, str) and not content.strip())


def is_mark(content: CellValue) -> bool:
    return isinstance(content, str) and _clean(content).casefold() in _MARKS


def find_match(value: CellValue, sources: list[Source]) -> Match | None:
    """Return how the value comes from its sources, or None if it does not."""
    try:
        # Each source can give the value on its own, as a year written twice.
        matches = [_match_one(value, source) for source in sources]
        if all(matches):
            return matches[0]
        if len(sources) == 1:
            return None
        if isinstance(value, str):
            is_joined = _is_joined(value, [_texts(source) for source in sources])
            return Match() if is_joined else None
        plain = as_plain_date(value)
        if isinstance(plain, date) and not isinstance(plain, datetime):
            return _match_date(plain, [source.content for source in sources])
    except OverflowError:
        pass  # A number too large to come from Excel.
    return None


def _match_one(value: CellValue, source: Source) -> Match | None:
    content = source.content
    # A boolean is also a number in Python: True == 1.
    if isinstance(value, bool) or (
        isinstance(content, bool) and not isinstance(value, str)
    ):
        return Match() if value is content else None
    if isinstance(value, str):
        return _match_text(value, source)
    if isinstance(value, int | float):
        return _match_number(value, source)
    plain, content = as_plain_date(value), as_plain_date(content)
    if type(plain) is type(content) and plain == content:
        return Match()
    if isinstance(plain, datetime):
        is_same = isinstance(content, str) and _read_datetime(content) == plain
        return Match() if is_same else None
    if isinstance(plain, date):
        return _match_date(plain, [content])
    if isinstance(plain, time) and isinstance(content, str):
        return Match() if _read_time(content) == plain else None
    return None


def _match_number(value: int | float, source: Source) -> Match | None:
    content = source.content
    if isinstance(content, date):
        parts = (content.year, content.month, content.day)
        return Match() if value in parts else None
    if isinstance(content, int | float):
        divisor = find_divisor(source.number_format)
        shown = content / divisor
        change = f"divided by {divisor:,}"
        if is_percent_format(source.number_format):
            shown *= 100
            change = "multiplied by 100"
        # Zero is the same in every unit, so it says nothing about the scale.
        is_scaled = shown != content
        if _is_same_number(value, content):
            zeros = _apply_zeros(content, source.number_format)
            scale = "saved" if is_scaled else None
            return Match(scale, change, divisor, lost_zeros=zeros is not None)
        is_shown = _is_same_number(value, shown)
        return Match("shown", change, divisor) if is_shown else None
    if not isinstance(content, str):
        return None
    found = None
    for number in find_numbers(content):
        for reading in number.readings:
            if _is_same_number(value, reading.number):
                found = Match(
                    reading=reading.mark,
                    is_ambiguous=reading.is_ambiguous,
                    lost_zeros=reading.lost_zeros,
                    ignores_parentheses=reading.ignores_parentheses,
                )
                if not (found.is_ambiguous or found.ignores_parentheses):
                    return found
    return found


def _is_same_number(a: int | float, b: int | float) -> bool:
    if isinstance(a, int) and isinstance(b, int):
        return a == b
    return math.isclose(a, b, rel_tol=_NOISE, abs_tol=0)


def _match_text(value: str, source: Source) -> Match | None:
    content, wanted = source.content, _clean(value)
    if isinstance(content, str):
        is_found = any(_contains(text, wanted) for text in _texts(source))
        return Match() if is_found else None
    if wanted not in _texts(source):
        return None
    zeros = _apply_zeros(content, source.number_format)
    return Match(lost_zeros=zeros is not None and wanted != zeros)


@lru_cache(maxsize=50_000)
def _texts(source: Source) -> tuple[str, ...]:
    """Return the ways to write a source as text."""
    content = source.content
    if isinstance(content, str):
        # A line break can be a space, nothing, or the end of a word cut in two.
        texts = (content, re.sub(r"\n", "", content), re.sub(r"-\s*\n\s*", "", content))
        return tuple(dict.fromkeys(_clean(text) for text in texts))
    if isinstance(content, bool):
        return str(content), str(content).upper()
    if isinstance(content, int | float):
        zeros = _apply_zeros(content, source.number_format)
        return (str(content),) if zeros is None else (str(content), zeros)
    if isinstance(content, date):
        text = as_plain_date(content).isoformat()
        return text, text.replace("T", " "), text[:10], text[:7], text[:4]
    return (str(content),)


def _apply_zeros(content: CellValue, number_format: str) -> str | None:
    """Return a code such as "0101" if the format adds zeros that are not saved."""
    match = _ZEROS_FORMAT.fullmatch(number_format)
    if not match or isinstance(content, bool) or not isinstance(content, int | float):
        return None
    decimals = len(match[2] or "")
    if len(match[1]) < 2 or content < 0:
        return None
    width = len(match[1]) + (decimals + 1 if decimals else 0)
    text = f"{content:0{width}.{decimals}f}"
    # The format can also round the number, or add nothing.
    return text if float(text) == content and text != str(content) else None


def _contains(text: str, wanted: str) -> bool:
    """Tell whether the text has that part, without cutting a word or a number."""
    if text == wanted:
        return True
    start = text.find(wanted)
    while start != -1:
        if _is_limit(text, start) and _is_limit(text, start + len(wanted)):
            return True
        start = text.find(wanted, start + 1)
    return False


def _is_limit(text: str, position: int) -> bool:
    if position in (0, len(text)):
        return True
    if text[position - 1].isalpha() and text[position].isalpha():
        return False
    return position not in _inside_numbers(text)


@lru_cache(maxsize=50_000)
def _inside_numbers(text: str) -> frozenset[int]:
    return frozenset(
        position
        for number in find_numbers(text)
        for position in range(number.start + 1, number.end)
    )


def _is_joined(value: str, sources: list[tuple[str, ...]]) -> bool:
    """Tell whether a text is made of its sources, using all of them."""
    joined = "".join(texts[0] for texts in sources)
    if _without_spaces(joined) == _without_spaces(value):
        return True
    wanted = Counter(_TOKENS.findall(_clean(value)))
    available: Counter = Counter()
    for texts in sources:
        tokens = _most_similar(texts, wanted)
        if not tokens & wanted:
            return False
        available += tokens
    return bool(wanted) and wanted <= available


def _most_similar(texts: Iterable[str], wanted: Counter) -> Counter:
    options = [Counter(_TOKENS.findall(text)) for text in texts]
    return max(options, key=lambda tokens: (tokens & wanted).total())


def _match_date(value: date, contents: list) -> Match | None:
    if any(is_blank(content) for content in contents):
        return None
    reading = find_date(value, contents)
    return reading and Match(reading=reading.first, is_ambiguous=reading.is_ambiguous)


def _read_datetime(text: str) -> datetime | None:
    try:
        return datetime.fromisoformat(text.strip())
    except ValueError:
        return None


def _read_time(text: str) -> time | None:
    match = re.fullmatch(r"([0-9]{1,2}):([0-9]{2})(?::([0-9]{2}))?", text.strip())
    try:
        return time(*(int(part or 0) for part in match.groups())) if match else None
    except ValueError:
        return None


@lru_cache(maxsize=50_000)
def _clean(text: str) -> str:
    """Join lines and extra spaces, and write each accent in one way."""
    return " ".join(unicodedata.normalize("NFC", text).split())


def _without_spaces(text: str) -> str:
    return "".join(_clean(text).split())
