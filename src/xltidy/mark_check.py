"""Find marks of the file, such as "P/" or "(e)", that the tables lost.

A mark often says that a figure is preliminary or estimated. A recipe can take only the
rest of its text, such as "April" from "April P/", and every value is still in the cell
it cites.
"""

import re
from collections.abc import Callable

from xltidy.report import Report, quote
from xltidy.result import FILE_ORIGIN, SHEET_ORIGIN, Result, Value

_LOST = (
    'These texts end with a mark, such as "P/" or "(e)", and rows that use them do not '
    "have it. It often says that a figure is preliminary or estimated. Keep it in its "
    "own column."
)

# Only what is usually a mark: "P/", "1/", "(e)", "(1)", "*", "¹" and the letter of
# "2024E". A longer text in parentheses is often a unit, "S/" is a currency, and "m²"
# is an area.
_MARK = re.compile(
    r"(?<=\S)(?:"
    r"\s*\((?P<inside>[^\W\d_]|\d{1,2}|\*+)\)"
    r"|\s+(?P<slash>(?![sS]/)[^\W\d_]|\d{1,2})/"
    r"|\s*(?P<symbol>\*+|(?<!m)[¹²³⁴-⁹]+|†|‡)"
    r"|(?<=(?<!\d)\d{4})\s?(?P<letter>[^\W\d_])/?"
    r")\s*"
)
# Next to a name, a number or an asterisk only sends to a footnote, as in "Lead 1/".
# Next to a year or a figure, it can say that it is preliminary.
_NUMBER = re.compile(r"[(−-]?\d[\d.,\s]*\)?")


def check_marks(result: Result, read: Callable[[str], object]) -> Report:
    """Compare the marks of the cells with the rows that cite them."""
    report = Report()
    marks: dict[str, str | None] = {}

    def get_mark(origin: str) -> str | None:
        if origin not in marks:
            is_cell = not origin.startswith((SHEET_ORIGIN, FILE_ORIGIN))
            marks[origin] = find_mark(read(origin)) if is_cell else None
        return marks[origin]

    for table in result.tables:
        lost: dict[tuple[str, str], None] = {}
        for row in table.rows:
            for name, value in row.items():
                if value.value is None or value.value == "":
                    continue
                for origin in value.origins:
                    if (name, origin) in lost or not (mark := get_mark(origin)):
                        continue
                    if not _has_mark(row, origin, mark, read):
                        lost[name, origin] = None
        for name, origin in lost:
            text, mark = quote(read(origin)), quote(marks[origin])
            report.warn(
                _LOST,
                f"Table {quote(table.name)}, column {quote(name)}: {quote(origin)} has "
                f"{text}, and its rows do not have {mark}",
            )
    return report


def find_mark(content: object) -> str | None:
    """Return the mark at the end of a text, without its parentheses or bar."""
    if not isinstance(content, str):
        return None
    text = " ".join(content.split())
    # The first place from which everything until the end is a mark.
    for match in _MARK.finditer(text):
        if match.end() == len(text):
            mark = next(group for group in match.groups() if group)
            is_status = mark.isalpha() or _NUMBER.fullmatch(text[: match.start()])
            return mark if is_status else None
    return None


def _has_mark(
    row: dict[str, Value], origin: str, mark: str, read: Callable[[str], object]
) -> bool:
    for value in row.values():
        if not isinstance(value.value, str):
            continue
        if origin in value.origins and _simplify(value.value) == mark.casefold():
            return True
        if origin in value.origins and find_mark(value.value) == mark:
            return True
        # The note that explains the mark also says it, as "P/ Preliminary figures".
        if any(_starts_with(read(other), mark) for other in value.origins):
            return True
    return False


def _simplify(text: str) -> str:
    return text.strip(" ()/").casefold()


def _starts_with(content: object, mark: str) -> bool:
    if not isinstance(content, str):
        return False
    first, _, rest = content.strip().partition(" ")
    # Without a sign, it is a word such as the "A" of "A new store".
    is_note = bool(rest) and not first.isalnum()
    return is_note and _simplify(first.rstrip(":.")) == mark.casefold()
