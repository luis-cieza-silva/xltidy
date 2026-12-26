"""Add up the parts of each declared total and compare them with the file.

The totals of the file are an independent way to find figures that are missing or in
the wrong place. The figures are never corrected: the file itself can be wrong.
"""

from collections import defaultdict
from collections.abc import Iterable
from dataclasses import dataclass, field
from decimal import Context, Decimal

from openpyxl.utils import get_column_letter

from xltidy._conversions import is_blank
from xltidy._numbers import read_number
from xltidy._sums import find_sums
from xltidy.book import Book, Cell, CellType, Range, Sheet
from xltidy.coverage_check import group_by_sheet
from xltidy.fillers import filler_origins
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
_UNDECLARED = (
    "The recipe declares no totals, and the file has some. Declare them, so that all "
    "of them are added up."
)
_MISSING = (
    "These numbers are in no table, but a total of the file includes them. If they are "
    "data, add them to a table."
)
_NOT_VERIFIED = "The total cannot be verified, because some parts have no number."
_NO_FIGURE = (
    "These totals cannot be verified, because the file has a number that may stand for "
    "missing data in their place."
)
_FILLER = ", which may stand for missing data"
_LARGE_TOLERANCE = "The difference is accepted, but rounding cannot explain it."

# Excel keeps 15 digits, and the last ones are lost when a file calculates its figures.
# A difference in the 13th digit is not a wrong figure.
_FLOAT_ERROR = Decimal("1e-13")
_MAX_EXAMPLES = 3
_SMALL_RANGE = 10_000
# A smaller difference still warns, but it does not make the figures doubtful.
_MIN_SHARE = 0.001

# One number can be the sum of others by chance.
_MIN_SUMS = 2
_MAX_LABEL = 30

Position = tuple[int, int]
# The name of the sheet, and the position in it.
Place = tuple[str, Position]


@dataclass(slots=True)
class Totals:
    report: Report
    # The numbers that add up other cells, declared by the recipe or not.
    added_up: set[Place]
    # The numbers that a total includes and that no table has.
    missing: set[Place]


def check_totals(book: Book, result: Result) -> Totals:
    report = Report()
    sheets = {sheet.name: sheet for sheet in book.sheets}
    fillers = group_by_sheet(filler_origins(book))
    verified = [t for t in result.totals if _check_total(t, sheets, fillers, report)]
    added_up, missing = _find_missing(result, verified, sheets, fillers, report)
    totals = Totals(report, added_up, missing)
    if not result.totals:
        report.checks[CHECK_NAME] = "Not checked: the recipe declares no totals"
        return totals

    label = "Passed" if verified else "Not checked"
    outcome = f"{label}: {len(verified):,} of {len(result.totals):,} totals"
    if accepted := report.warnings.get(_LARGE_TOLERANCE):
        outcome += f", {accepted.count:,} with an accepted difference"
    report.checks[CHECK_NAME] = outcome if report.passed else "Failed"
    return totals


def _find_missing(
    result: Result,
    verified: list[Total],
    sheets: dict[str, Sheet],
    fillers: dict[str, set[Position]],
    report: Report,
) -> tuple[set[Place], set[Place]]:
    """Warn about the numbers that a total includes and that no table has.

    Return the numbers that are a total, and the missing ones.

    The recipe can forget a total, or discard a figure with a false reason. So this also
    looks for the discarded numbers that are the sum of the cells next to them.
    """
    used = group_by_sheet(
        origin
        for table in result.tables
        for row in table.rows
        for value in row.values()
        for origin in value.origins
    )
    declared = group_by_sheet(total.total for total in result.totals)
    known = {(name, position) for name in declared for position in declared[name]}
    in_tables = {(name, position) for name in used for position in used[name]}

    # The parts of each total. A declared one says more than one that was found.
    parts_of: dict[Place, list[Place]] = {}
    sums: dict[Place, list[Place]] = {}
    for name, sheet in sheets.items():
        totals = declared.get(name, set())
        others = sheet.cells.keys() - used.get(name, set()) - totals
        # Ten missing figures add up to a number that says nothing.
        others -= fillers.get(name, set())
        for position, parts in find_sums(sheet, others, totals).items():
            places = sums[name, position] = [(name, part) for part in parts]
            known.add((name, position))
            # With one number and zeros, it can be the same figure in two places.
            if sum(_get_number(sheets, place) != 0 for place in places) > 1:
                parts_of[name, position] = places
    found = [
        place
        for place, parts in sorted(parts_of.items())
        if any(part in in_tables for part in parts)
    ]
    for total in verified:
        name, place = _split(total.total)
        parts_of[name, (place.first_row, place.first_column)] = [
            (sheet_name, (cell.row, cell.column))
            for part in total.parts
            for sheet_name, block in [_split(part)]
            for cell in _find_parts({sheet_name: [block]}, sheets, fillers).cells
        ]

    # The other sums have nothing to do with the tables.
    added_up = {
        place
        for place, parts in sums.items()
        if any(part in in_tables or part in known for part in parts)
    }
    for total in verified:
        name, place = _split(total.total)
        added_up.add((name, (place.first_row, place.first_column)))
    reached = _find_reached(parts_of, in_tables)
    total_lines = _find_total_lines(parts_of)
    missing_places: set[Place] = set()
    lines: dict[tuple[str, str, int], _Missing] = {}
    for place, parts in sorted(parts_of.items()):
        missing = {}
        for part in parts:
            is_filler = part[1] in fillers.get(part[0], ())
            if part not in in_tables and part not in known and not is_filler:
                number = _get_number(sheets, part)
                if number:
                    missing[part] = number
        if not any(part in in_tables for part in parts):
            # Without any part that leads to a table, it can be the total of something
            # else. A part next to other subtotals is one too, although it does not add
            # up, such as the one of a region with a city that has no figure.
            if not any(part in reached for part in parts):
                continue
            missing = {
                part: number
                for part, number in missing.items()
                if total_lines.isdisjoint(_get_lines(part))
            }
        if not missing:
            continue
        missing_places |= missing.keys()
        for part in missing:
            line = _get_line(part, place)
            lines.setdefault(line, _Missing(place, sum(missing.values()))).add(part)
    for (name, kind, _), line in sorted(lines.items(), key=lambda item: item[0]):
        total = _get_number(sheets, line.total)
        size = max(abs(total), abs(line.sum))
        whole, reached, difference = _shorten(total, total - line.sum, line.sum)
        report.warn(
            _MISSING,
            f"{quote(name)}, {line.describe(kind, sheets[name])}. The total "
            f"{quote(_name(line.total))}{_describe_label(sheets, line.total)} has "
            f"{whole}, and its other parts add up to {reached}. The difference is "
            f"{difference}",
            weight=float(abs(line.sum) / size),
            is_doubtful=True,
        )

    if not result.totals:
        _warn_undeclared(found, parts_of, report)
    return added_up, missing_places


def _find_reached(
    parts_of: dict[Place, list[Place]], in_tables: set[Place]
) -> set[Place]:
    """Return the cells of the tables, and the totals that add up any of them.

    A total can have subtotals as its parts, which are in no table.
    """
    totals_of = defaultdict(list)
    for total, parts in parts_of.items():
        for part in parts:
            totals_of[part].append(total)
    reached = set(in_tables)
    pending = [part for part in totals_of if part in in_tables]
    while pending:
        for total in totals_of.get(pending.pop(), ()):
            if total not in reached:
                reached.add(total)
                pending.append(total)
    return reached


def _find_total_lines(
    parts_of: dict[Place, list[Place]],
) -> set[tuple[str, str, int]]:
    """Return the rows with totals of columns, and the columns with totals of rows."""
    lines = set()
    for total, parts in parts_of.items():
        row, column = _get_lines(total)
        lines_of_parts = [_get_lines(part) for part in parts]
        if all(line[1] == column for line in lines_of_parts):
            lines.add(row)
        elif all(line[0] == row for line in lines_of_parts):
            lines.add(column)
    return lines


def _get_lines(place: Place) -> tuple[tuple[str, str, int], tuple[str, str, int]]:
    name, (row, column) = place
    return (name, "row", row), (name, "column", column)


def _warn_undeclared(
    found: list[Place], parts_of: dict[Place, list[Place]], report: Report
) -> None:
    if len(found) < _MIN_SUMS:
        report.warn(_NONE)
        return
    for place in found:
        parts = [part for _, part in parts_of[place]]
        report.warn(
            _UNDECLARED,
            f"{quote(_name(place))} is the sum of {len(parts):,} numbers, from "
            f"{_name_cell(min(parts))} to {_name_cell(max(parts))}",
            is_doubtful=True,
        )


@dataclass(slots=True)
class _Missing:
    """Numbers of a row or column that are in no table, and a total with them."""

    total: Place
    # What the total has of them.
    sum: Decimal
    cells: set[Position] = field(default_factory=set)

    def add(self, place: Place) -> None:
        self.cells.add(place[1])

    def describe(self, kind: str, sheet: Sheet) -> str:
        row, column = first = min(self.cells)
        line = str(row)
        if kind == "column":
            line = get_column_letter(column)
            above = ((r, column) for r in range(row - 1, 0, -1))
            label = _find_text(sheet, above)
        else:
            label = _find_text(sheet, ((row, c) for c in range(column - 1, 0, -1)))
        if label:
            line += f" ({quote(label, _MAX_LABEL)})"
        count = "1 number" if len(self.cells) == 1 else f"{len(self.cells):,} numbers"
        return f"{kind} {line}, from {_name_cell(first)}: {count}"


def _find_text(sheet: Sheet, places: Iterable[Position]) -> str:
    """Return the first text of those cells, which is probably a label."""
    for place in places:
        cell = sheet.cells.get(place)
        if cell and isinstance(cell.value, str) and not is_blank(cell.value):
            if not _read(cell):
                return cell.value
    return ""


def _describe_label(sheets: dict[str, Sheet], place: Place) -> str:
    name, (row, column) = place
    left = ((row, c) for c in range(column - 1, 0, -1))
    label = _find_text(sheets[name], left)
    return f" ({quote(label, _MAX_LABEL)})" if label else ""


def _get_line(part: Place, total: Place) -> tuple[str, str, int]:
    """Return the line of a part that is not the one of its total.

    The total of a row can miss one column, which other rows miss too.
    """
    name, (row, column) = part
    if (name, row) == (total[0], total[1][0]):
        return name, "column", column
    return name, "row", row


def _get_number(sheets: dict[str, Sheet], place: Place) -> Decimal:
    """Return the number of a cell, or zero if it has none."""
    name, position = place
    return next(iter(_read(sheets[name].cells[position]).values()), Decimal())


def _split(origin: str) -> tuple[str, Range]:
    name, _, cells = origin.rpartition("!")
    return name, Range.parse(cells)


def _name(place: Place) -> str:
    return f"{place[0]}!{_name_cell(place[1])}"


def _name_cell(position: Position) -> str:
    return f"{get_column_letter(position[1])}{position[0]}"


@dataclass(slots=True)
class _Parts:
    cells: list[Cell]
    # Those that have a number that may stand for missing data.
    fillers: set[Cell]
    # How many positions have nothing.
    empty: int
    hidden: int


def _check_total(
    total: Total,
    sheets: dict[str, Sheet],
    fillers: dict[str, set[Position]],
    report: Report,
) -> bool:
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

    parts = _find_parts(ranges, sheets, fillers)
    is_filler = position in fillers.get(name, ())
    return _compare(total, cell, parts, report, is_filler=is_filler)


def _find_parts(
    ranges: dict[str, list[Range]],
    sheets: dict[str, Sheet],
    fillers: dict[str, set[Position]],
) -> _Parts:
    """Find the cells of the parts. A cell in two ranges counts once."""
    parts = _Parts([], set(), empty=0, hidden=0)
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
        missing = found & fillers.get(name, set())
        parts.fillers |= {sheet.cells[position] for position in missing}
        parts.empty += len(empty)
        parts.hidden += sum(sheet.is_hidden(sheet.cells[p]) for p in found)
    return parts


def _compare(
    total: Total, cell: Cell, parts: _Parts, report: Report, *, is_filler: bool
) -> bool:
    best, count, others, empty = _add_parts(cell, parts, set())
    # A number such as -99 can be a figure. It is one if the total adds up with it.
    if (is_filler or parts.fillers) and not best.is_within(total):
        if is_filler:
            report.warn(_NO_FIGURE, f"{quote(total.total)} has {_describe(cell)}")
            return False
        best, count, others, empty = _add_parts(cell, parts, parts.fillers)

    whole, reached, missing = _shorten(best.total, best.sum, best.difference)
    detail = (
        f"{quote(total.total)} has {whole}, and its {count:,} "
        f"parts add up to {reached}. The difference is {missing}"
    )
    # Compared with the figures, so 900 of 1,000 goes before 1,000 of 1,000,000.
    size = max(abs(best.total), abs(best.sum))
    weight = float(abs(best.difference) / size) if size else 0.0
    if weight >= _MIN_SHARE:
        detail += f", {weight:.1%} of the figure"
    if parts.hidden:
        detail += f". {parts.hidden:,} of its parts are hidden"

    difference = abs(best.difference)
    if count and best.is_within(total):
        if difference > best.rounding + best.float_error:
            report.warn(
                _LARGE_TOLERANCE,
                f"{detail}. {_describe_rounding(best.rounding, difference)}",
                weight=weight,
                is_doubtful=weight >= _MIN_SHARE,
            )
        return True

    if others or empty:
        shown = others[:_MAX_EXAMPLES]
        missing = [
            f"{part.coordinate} has {_describe(part)}"
            + (_FILLER if part in parts.fillers else "")
            for part in shown
        ]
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

    def is_within(self, total: Total) -> bool:
        """Tell whether the tolerance of the total accepts the difference."""
        accepted = Decimal(repr(total.tolerance)) + self.float_error
        return abs(self.difference) <= accepted


def _add_parts(
    cell: Cell, parts: _Parts, without: set[Cell]
) -> tuple[_Sum, int, list[Cell], int]:
    """Return the sum, how many parts have a number, the others and the empty ones."""
    numbers, others, empty = [], [], parts.empty
    for part in parts.cells:
        readings = _read(part)
        if part in without:
            others.append(part)
        elif readings:
            numbers.append(readings)
        elif is_blank(part.value) and part.type is not CellType.NOT_CALCULATED:
            empty += 1
        else:
            others.append(part)

    # A text such as "1.234" has two readings, and all the cells must use the same.
    sums = [_add_up(_read(cell), numbers, mark) for mark in (".", ",")]
    best = min(sums, key=lambda result: abs(result.difference))
    return best, len(numbers), others, empty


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


def _shorten(total: Decimal, reached: Decimal, difference: Decimal) -> list[str]:
    """Return them without the decimals that do not matter to see the difference."""
    numbers = (total, reached, difference)
    if difference:
        decimals = max(2, 2 - difference.adjusted())
        numbers = tuple(round(number, decimals) for number in numbers)
    return [_format(number) for number in numbers]


def _describe_rounding(rounding: Decimal, difference: Decimal) -> str:
    if rounding * 1000 < difference:
        return "Rounding explains almost nothing of it"
    return f"Rounding explains up to {_format(rounding)}"


def _format(number: Decimal) -> str:
    """Return a number with the digits that Excel keeps, and thousands separators."""
    rounded = +Context(prec=15).create_decimal(number).normalize()
    return f"{rounded:,f}" if abs(rounded.adjusted()) < 20 else f"{rounded}"
