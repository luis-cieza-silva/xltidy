"""Add up the parts of each declared total and compare them with the file.

The totals of the file are an independent way to find figures that are missing or in
the wrong place. The figures are never corrected: the file itself can be wrong.
"""

from dataclasses import dataclass
from decimal import Context, Decimal

from xltidy._conversions import is_blank
from xltidy._numbers import read_number
from xltidy.book import Book, Cell, CellType, Range, Sheet
from xltidy.report import Report, quote
from xltidy.result import Result, Total

CHECK_NAME = "Totals add up"

_NO_SHEET = "A total cites a sheet that is not in the file."
_NOT_A_NUMBER = "The recipe declares a total in a cell without a number."
_OWN_PART = "A total is one of its own parts."
_DIFFERENT = "The parts do not add up to the total."

_NONE = (
    "The recipe declares no totals. If the file has any, declare them: they help to "
    "find figures that are missing or in the wrong place."
)
_NOT_VERIFIED = "The total cannot be verified, because some parts have no number."
_LARGE_TOLERANCE = "The difference is accepted, but rounding cannot explain it."

# Excel keeps 15 digits, and the last ones are lost when a file calculates its figures.
# A difference in the 13th digit is not a wrong figure.
_FLOAT_ERROR = Decimal("1e-13")
_MAX_EXAMPLES = 3
_SMALL_RANGE = 10_000
# A smaller difference still warns, but it does not make the figures doubtful.
_MIN_SHARE = 0.001

Position = tuple[int, int]


def check_totals(book: Book, result: Result) -> Report:
    report = Report()
    if not result.totals:
        report.warn(_NONE)
        report.checks[CHECK_NAME] = "Not checked: the recipe declares no totals"
        return report

    sheets = {sheet.name: sheet for sheet in book.sheets}
    verified = sum(_check_total(total, sheets, report) for total in result.totals)
    label = "Passed" if verified else "Not checked"
    outcome = f"{label}: {verified:,} of {len(result.totals):,} totals"
    if accepted := report.warnings.get(_LARGE_TOLERANCE):
        outcome += f", {accepted.count:,} with an accepted difference"
    report.checks[CHECK_NAME] = outcome if report.passed else "Failed"
    return report


@dataclass(slots=True)
class _Parts:
    cells: list[Cell]
    # How many positions have nothing.
    empty: int
    hidden: int


def _check_total(total: Total, sheets: dict[str, Sheet], report: Report) -> bool:
    """Return whether the total was verified."""
    name, _, coordinate = total.total.rpartition("!")
    places = [part.rpartition("!") for part in total.parts]
    for sheet_name in (name, *(place[0] for place in places)):
        if sheet_name not in sheets:
            report.fail(_NO_SHEET, f"{quote(total.total)}: {quote(sheet_name)}")
            return False

    place = Range.parse(coordinate)
    position = (place.first_row, place.first_column)
    cell = sheets[name].cells.get(position)
    if cell is None or not _read(cell):
        content = "nothing" if cell is None else _describe(cell)
        report.fail(_NOT_A_NUMBER, f"{quote(total.total)} has {content}")
        return False

    ranges: dict[str, list[Range]] = {}
    for sheet_name, _, cells in places:
        ranges.setdefault(sheet_name, []).append(Range.parse(cells))
    if any(position in block for block in ranges.get(name, ())):
        report.fail(_OWN_PART, quote(total.total))
        return False

    parts = _find_parts(ranges, sheets)
    return _compare(total, cell, parts, report)


def _find_parts(ranges: dict[str, list[Range]], sheets: dict[str, Sheet]) -> _Parts:
    """Find the cells of the parts. A cell in two ranges counts once."""
    parts = _Parts([], empty=0, hidden=0)
    for name, blocks in ranges.items():
        sheet = sheets[name]
        found: set[Position] = set()
        empty: set[Position] = set()
        for block in blocks:
            height = block.last_row - block.first_row + 1
            width = block.last_column - block.first_column + 1
            if height * width > max(len(sheet.cells), _SMALL_RANGE):
                # A range can cover whole columns, with millions of empty cells.
                inside = {position for position in sheet.cells if position in block}
                found |= inside
                parts.empty += height * width - len(inside)
                continue
            for row in range(block.first_row, block.last_row + 1):
                for column in range(block.first_column, block.last_column + 1):
                    position = (row, column)
                    (found if position in sheet.cells else empty).add(position)
        parts.cells += [sheet.cells[position] for position in sorted(found)]
        parts.empty += len(empty)
        parts.hidden += sum(sheet.is_hidden(sheet.cells[p]) for p in found)
    return parts


def _compare(total: Total, cell: Cell, parts: _Parts, report: Report) -> bool:
    numbers, others, empty = [], [], parts.empty
    for part in parts.cells:
        if readings := _read(part):
            numbers.append(readings)
        elif is_blank(part.value) and part.type is not CellType.NOT_CALCULATED:
            empty += 1
        else:
            others.append(part)

    # A text such as "1.234" has two readings, and all the cells must use the same.
    sums = [_add_up(_read(cell), numbers, mark) for mark in (".", ",")]
    best = min(sums, key=lambda result: abs(result.difference))
    detail = (
        f"{quote(total.total)} has {_format(best.total)}, and its {len(numbers):,} "
        f"parts add up to {_format(best.sum)}. "
        f"The difference is {_format(best.difference)}"
    )
    # Compared with the figures, so 900 of 1,000 goes before 1,000 of 1,000,000.
    size = max(abs(best.total), abs(best.sum))
    weight = float(abs(best.difference) / size) if size else 0.0
    if weight >= _MIN_SHARE:
        detail += f", {weight:.1%} of the figure"
    if parts.hidden:
        detail += f". {parts.hidden:,} of its parts are hidden"

    difference = abs(best.difference)
    if numbers and difference <= Decimal(repr(total.tolerance)) + best.float_error:
        if difference > best.rounding + best.float_error:
            report.warn(
                _LARGE_TOLERANCE,
                f"{detail}. Rounding explains up to {_format(best.rounding)}",
                weight=weight,
                is_doubtful=weight >= _MIN_SHARE,
            )
        return True

    if others or empty:
        shown = others[:_MAX_EXAMPLES]
        missing = [f"{part.coordinate} has {_describe(part)}" for part in shown]
        if len(others) > _MAX_EXAMPLES:
            missing.append(f"{len(others) - _MAX_EXAMPLES:,} more")
        if empty:
            missing.append(f"{empty:,} empty")
        report.warn(_NOT_VERIFIED, f"{detail}. Without a number: {', '.join(missing)}")
        return False

    if difference <= best.rounding:
        detail += f". Rounding can explain it: use a tolerance of {_format(difference)}"
    report.fail(_DIFFERENT, detail, weight=weight)
    return False


@dataclass(slots=True)
class _Sum:
    total: Decimal
    sum: Decimal
    # The largest differences that floats and rounded figures can explain.
    float_error: Decimal
    rounding: Decimal

    @property
    def difference(self) -> Decimal:
        return self.total - self.sum


def _add_up(
    total: dict[str, Decimal], parts: list[dict[str, Decimal]], mark: str
) -> _Sum:
    figure, numbers = total[mark], [part[mark] for part in parts]
    size = abs(figure) + sum(map(abs, numbers))
    # 10.5 was rounded to 0.1, so it can be off by 0.05. The parts share the decimals
    # of the most precise one: 10 may be 10.0. The total can have fewer.
    step, total_step = min(map(_find_step, numbers), default=0), _find_step(figure)
    if min(step, total_step) < 3:
        # Zeros at the end mean rounding only if all are at least in thousands.
        step, total_step = min(step, 0), min(total_step, 0)
    half = Decimal(1) / 2
    return _Sum(
        figure,
        sum(numbers, Decimal()),
        float_error=size * _FLOAT_ERROR,
        rounding=len(numbers) * half.scaleb(step) + half.scaleb(total_step),
    )


def _find_step(number: Decimal) -> int:
    """Return the power of ten of the last digit: -1 for 10.5, and 3 for 12000."""
    return number.normalize().as_tuple().exponent if number else 0


def _read(cell: Cell) -> dict[str, Decimal]:
    """Return the number of a cell with each decimal mark, or nothing."""
    if cell.type is CellType.NUMBER and not isinstance(cell.value, bool):
        number = Decimal(repr(cell.value))
        return {".": number, ",": number}
    if not isinstance(cell.value, str):
        return {}
    readings = read_number(cell.value)
    if not readings:
        return {}
    # Without a reading for a mark, the text is clear, and there is only one.
    by_mark = {reading.mark: reading for reading in reversed(readings)}
    chosen = {mark: by_mark.get(mark, readings[0]) for mark in (".", ",")}
    return {mark: Decimal(repr(reading.number)) for mark, reading in chosen.items()}


def _describe(cell: Cell) -> str:
    if cell.type is CellType.NOT_CALCULATED:
        return "a formula without a result"
    return quote(cell.value)


def _format(number: Decimal) -> str:
    """Return a number with the digits that Excel keeps, and thousands separators."""
    rounded = +Context(prec=15).create_decimal(number).normalize()
    return f"{rounded:,f}" if abs(rounded.adjusted()) < 20 else f"{rounded}"
