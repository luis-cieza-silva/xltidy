"""Find numbers that stand in for missing data, such as -999999.999.

They look like data, so they can end up in a table, in a sum or in an average. Nothing
here changes them: a person or a recipe has to decide.
"""

from collections import Counter
from dataclasses import dataclass, field
from decimal import Decimal

from xltidy.book import Book, BookWarning, Cell, CellType, CellValue
from xltidy.report import Report, quote
from xltidy.result import Result

_IN_TABLE = (
    "This number may stand for missing data, and it is in a table as a figure. "
    "The recipe can leave it empty with Value(None, cell)."
)

# With more digits, it is a -100 that a calculation left as -99.99999999999999.
_MAX_DIGITS = 14
# A sum of a short one, such as -198, is too common to say anything.
_MIN_DIGITS_FOR_SUMS = 6
_MAX_SUMMED = 1000


@dataclass(slots=True)
class Fillers:
    # The cells of each number that repeats, by sheet.
    repeated: dict[float, dict[str, list[Cell]]] = field(default_factory=dict)
    # The cells with a sum of them, by the number and the sheet.
    sums: dict[float, dict[str, list[Cell]]] = field(default_factory=dict)


def is_all_nines(value: CellValue) -> bool:
    """Tell whether it is a negative number made only of nines, from -99."""
    if isinstance(value, bool) or not isinstance(value, int | float) or value > -99:
        return False
    digits = _digits(value)
    return set(digits) == {"9"} and len(digits) <= _MAX_DIGITS


def find_fillers(book: Book) -> Fillers:
    """Find the numbers made only of nines that repeat in the file, and their sums."""
    numbers = [
        (sheet.name, cell)
        for sheet in book.sheets
        for cell in sheet.cells.values()
        if cell.type is CellType.NUMBER and cell.value <= -99
    ]
    counts = Counter(cell.value for _, cell in numbers if is_all_nines(cell.value))
    repeated = {value for value, count in counts.items() if count > 1}
    long = [v for v in repeated if len(_digits(v)) >= _MIN_DIGITS_FOR_SUMS]
    # Ten times -999999.999 is -9999999.99, which is also made only of nines.
    long = [v for v in long if not any(_is_sum(v, other) for other in long)]
    repeated -= {v for v in repeated if any(_is_sum(v, other) for other in long)}

    fillers = Fillers()
    for sheet, cell in numbers:
        if cell.value in repeated:
            group, value = fillers.repeated, cell.value
        else:
            group = fillers.sums
            value = next((v for v in long if _is_sum(cell.value, v)), None)
        if value is not None:
            group.setdefault(value, {}).setdefault(sheet, []).append(cell)
    return fillers


class FillerNumbers:
    """The numbers that stand for missing data in a file, and the sums of them.

    A sum can lose its sign: a margin of two missing figures can be 999999.999.
    """

    def __init__(self, book: Book):
        self._repeated = set(find_fillers(book).repeated)
        self._long = [
            v for v in self._repeated if len(_digits(v)) >= _MIN_DIGITS_FOR_SUMS
        ]

    def __contains__(self, value: CellValue) -> bool:
        if isinstance(value, bool) or not isinstance(value, int | float):
            return False
        if value in self._repeated:
            return True
        size = -abs(value)
        return any(size == v or _is_sum(size, v) for v in self._long)


def filler_warnings(book: Book) -> list[BookWarning]:
    fillers = find_fillers(book)
    return [
        BookWarning(message.format(_plain(value)), sheet, _coordinates(cells))
        for group, message in (
            (
                fillers.repeated,
                "The number {} repeats, so it may stand for missing data.",
            ),
            (fillers.sums, "These numbers may be sums of {}, which is missing data."),
        )
        for value, sheets in group.items()
        for sheet, cells in sheets.items()
    ]


def filler_origins(book: Book) -> set[str]:
    """Return the cells with one of these numbers, such as "Table 1!C7"."""
    return {
        f"{warning.sheet}!{coordinate}"
        for warning in filler_warnings(book)
        for coordinate in warning.cells
    }


def check_fillers(book: Book, result: Result) -> Report:
    """Warn about the values of the tables that come from one of these cells."""
    report = Report()
    found = filler_origins(book)
    if not found:
        return report
    for table in result.tables:
        for number, row in enumerate(table.rows, start=1):
            for column, value in row.items():
                if value.value is not None and not found.isdisjoint(value.origins):
                    report.warn(
                        _IN_TABLE,
                        f"Table {quote(table.name)}, row {number:,}, column "
                        f"{quote(column)}: {quote(value.value)}",
                        is_doubtful=True,
                    )
    return report


def _is_sum(number: float, filler: float) -> bool:
    times = number / filler
    return (
        1 < round(times) <= _MAX_SUMMED
        and abs(number - round(times) * filler) <= abs(number) * 1e-12
    )


def _digits(value: float) -> str:
    return _plain(value).lstrip("-").replace(".", "")


def _plain(value: float) -> str:
    """Write a number without separators or exponents."""
    return f"{Decimal(repr(value)):f}"


def _coordinates(cells: list[Cell]) -> tuple[str, ...]:
    return tuple(cell.coordinate for cell in cells)
