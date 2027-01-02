"""Find numbers that stand in for missing data, such as -999999.999."""

from collections import Counter
from dataclasses import dataclass, field
from decimal import Decimal

from driftmend.book import (
    Book,
    BookWarning,
    Cell,
    CellType,
    CellValue,
    WarningKind,
)

# With more digits, it is a rounding error, such as -99.99999999999999.
_MAX_DIGITS = 14
# A shorter sum, such as -198, is too common to say anything.
_MIN_DIGITS_FOR_SUMS = 6
_MAX_SUMMED = 1000


@dataclass(slots=True)
class Fillers:
    repeated: dict[float, dict[str, list[Cell]]] = field(default_factory=dict)
    sums: dict[float, dict[str, list[Cell]]] = field(default_factory=dict)


def is_all_nines(value: CellValue) -> bool:
    if isinstance(value, bool) or not isinstance(value, int | float) or value > -99:
        return False
    digits = _digits(value)
    return set(digits) == {"9"} and len(digits) <= _MAX_DIGITS


def find_fillers(book: Book) -> Fillers:
    numbers = [
        (sheet.name, cell)
        for sheet in book.sheets
        for cell in sheet.cells.values()
        if cell.type is CellType.NUMBER and cell.value <= -99
    ]
    counts = Counter(cell.value for _, cell in numbers if is_all_nines(cell.value))
    repeated = {value for value, count in counts.items() if count > 1}
    long = [v for v in repeated if len(_digits(v)) >= _MIN_DIGITS_FOR_SUMS]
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


def filler_warnings(book: Book) -> list[BookWarning]:
    fillers = find_fillers(book)
    return [
        BookWarning(message.format(_plain(value)), sheet, _coordinates(cells), kind)
        for group, kind, message in (
            (
                fillers.repeated,
                WarningKind.FILLER,
                "The number {} repeats, so it may stand for missing data.",
            ),
            (
                fillers.sums,
                WarningKind.FILLER_SUM,
                "These numbers may be sums of {}, which is missing data.",
            ),
        )
        for value, sheets in group.items()
        for sheet, cells in sheets.items()
    ]


def _is_sum(number: float, filler: float) -> bool:
    times = number / filler
    return (
        1 < round(times) <= _MAX_SUMMED
        and abs(number - round(times) * filler) <= abs(number) * 1e-12
    )


def _digits(value: float) -> str:
    return _plain(value).lstrip("-").replace(".", "")


def _plain(value: float) -> str:
    return f"{Decimal(repr(value)):f}"


def _coordinates(cells: list[Cell]) -> tuple[str, ...]:
    return tuple(cell.coordinate for cell in cells)
