"""Read the figures that a file has as text, such as "1.234,56"."""

import re
from collections.abc import Iterable

COMMA, PERIOD = ",", "."
# All the figures are as "1.234", so the mark cannot be known.
UNKNOWN = "?"

_PLAIN = re.compile(r"(0|[1-9]\d*)?")
_THOUSANDS = {
    COMMA: re.compile(r"[1-9]\d{0,2}([. '’]\d{3})+"),
    PERIOD: re.compile(r"[1-9]\d{0,2}([, '’]\d{3})+"),
}
_ONE_GROUP = re.compile(r"[1-9]\d{0,2}[.,]\d{3}")
_CODES = re.compile(r"\d+(\s*[-,/–]\s*\d+)+")


def read_figure(value: object, mark: str = PERIOD) -> int | float | None:
    text = _clean(value)
    if not text:
        return None
    for some in (mark, COMMA if mark == PERIOD else PERIOD):
        if (figure := _read(text, some)) is not None:
            return figure
    return None


def find_mark(values: Iterable[object]) -> str | None:
    marks = set()
    unknown = set()
    for value in values:
        text = _clean(value).lstrip("+-")
        if _ONE_GROUP.fullmatch(text):
            unknown.add(COMMA if COMMA in text else PERIOD)
            continue
        read = [mark for mark in (COMMA, PERIOD) if _read(text, mark) is not None]
        if len(read) == 1:
            marks.add(read[0])
    if len(marks) == 1:
        return marks.pop()
    if marks:
        return PERIOD
    return UNKNOWN + "".join(sorted(unknown)) if unknown else None


def is_code(value: object) -> bool:
    return (
        isinstance(value, str)
        and read_figure(value) is None
        and bool(_CODES.fullmatch(value.strip()))
    )


def is_marked_figure(value: object) -> bool:
    return bool(re.search(r"[.,]", _clean(value))) and read_figure(value) is not None


def has_one_group(value: object) -> bool:
    return bool(_ONE_GROUP.fullmatch(_clean(value).lstrip("+-")))


def _clean(value: object) -> str:
    return " ".join(value.split()) if isinstance(value, str) else ""


def _read(text: str, mark: str) -> int | float | None:
    sign = -1 if text[:1] == "-" else 1
    whole, found, decimals = text.lstrip("+-").partition(mark)
    if found and not (decimals.isascii() and decimals.isdigit()):
        return None
    if _THOUSANDS[mark].fullmatch(whole):
        whole = re.sub(r"\D", "", whole)
    elif not _PLAIN.fullmatch(whole) or not (whole or decimals):
        return None
    if found:
        return sign * float(f"{whole or 0}.{decimals}")
    return sign * int(whole)
