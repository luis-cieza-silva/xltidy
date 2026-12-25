"""Find figures in thousands, or another scale, whose table does not say it.

There are two cases, and they are opposite. If the number format divides the number, the
file saves soles and shows thousands of soles: the check of the origins looks at it. If
it does not, the figure is in thousands because the file says so. Nothing can prove that
the file is wrong, so the table must say the same.
"""

from bisect import bisect_left, bisect_right
from collections import defaultdict
from collections.abc import Iterator
from dataclasses import dataclass
from functools import cached_property

from openpyxl.utils import get_column_letter

from xltidy._conversions import is_blank
from xltidy._dates import is_period
from xltidy._shared import find_divisor, is_percent_format
from xltidy._units import (
    SCALES,
    find_unit_scale,
    is_percentage,
    is_title_with_unit,
    is_unit_of,
    name_says_scale,
    says_scale,
)
from xltidy.book import Book, Cell, CellType, CellValue, Sheet
from xltidy.coverage_check import Position, group_by_sheet
from xltidy.mixed_check import find_figures
from xltidy.report import Report, quote
from xltidy.result import Result, Table, Value

_LOST = (
    "The file says that these figures are in thousands, or in another scale, and the "
    "table does not say it. Add a column with the unit and cite its cell, or put it in "
    "the name of the column, such as value_thousands_usd."
)
_WITHOUT_SCALE = (
    "The unit is wrong. The file says that these figures are in thousands, or in "
    "another scale, and Excel does not divide them. Keep the scale in the unit: "
    '"thousands of dollars", and not "dollars".'
)
_ONLY_IN_TITLE = (
    "The unit does not say that these figures are in thousands, or in another scale, "
    "and only a title in their row does. Excel does not divide them, so keep the scale "
    'in the unit: "thousands of dollars", and not "dollars".'
)


def check_units(book: Book, result: Result) -> Report:
    report = Report()
    sheets = {sheet.name: _Sheet(sheet) for sheet in book.sheets}
    blocks = [b for table in result.tables for b in _read_blocks(table, sheets)]
    for block in blocks:
        found: dict[tuple[str, _Unit], list[Position]] = defaultdict(list)
        for figure, unit in block.find_lost_units():
            found[block.find_problem(figure, unit), unit].append(figure)
        others = [b for b in blocks if b is not block and b.sheet is block.sheet]
        for (problem, unit), figures in found.items():
            example, weight = block.describe(unit, figures), len(figures)
            if problem == _WITHOUT_SCALE:
                report.fail(problem, example, weight=weight)
            elif problem != _LOST or not block.is_of_others(unit, figures, others):
                report.warn(problem, example, weight=weight, is_doubtful=True)
    return report


@dataclass(frozen=True, slots=True)
class _Unit:
    """A text of the file with the unit of some figures."""

    text: str
    coordinate: str
    row: int
    # More than one column if the cell is merged.
    first_column: int
    last_column: int
    # None for a percentage.
    scale: int | None


class _Sheet:
    """The texts of a sheet that say a unit."""

    def __init__(self, sheet: Sheet):
        self.name = sheet.name
        self.cells = sheet.cells
        self._merged = {
            (block.first_row, block.first_column): block.last_column
            for block in sheet.merged
        }

    @cached_property
    def units(self) -> list[_Unit]:
        """In the order of the sheet: by row, and from left to right."""
        units = []
        for (row, column), cell in sorted(self.cells.items()):
            if cell.type is CellType.TEXT:
                scale = find_unit_scale(cell.value)
                if scale or is_percentage(cell.value):
                    last = self._merged.get((row, column), column)
                    units.append(
                        _Unit(cell.value, cell.coordinate, row, column, last, scale)
                    )
        return units

    @cached_property
    def by_row(self) -> dict[int, list[_Unit]]:
        rows = defaultdict(list)
        for unit in self.units:
            rows[unit.row].append(unit)
        return dict(rows)

    @cached_property
    def _figures(self) -> list[Position]:
        return [
            position
            for position, cell in self.cells.items()
            if cell.type is CellType.NUMBER and not is_period(cell.value)
        ]

    @cached_property
    def _rows_with_figures(self) -> set[int]:
        return {row for row, _ in self._figures}

    @cached_property
    def _columns_with_figures(self) -> set[int]:
        return {column for _, column in self._figures}

    def is_title(self, unit: _Unit, column: int) -> bool:
        """Tell whether a unit on the left of a column can be the one of its figures.

        A row with figures only says its own unit, and a header the one of its column.
        """
        is_header = (
            unit.first_column in self._columns_with_figures
            and (unit.row, column) in self.cells
        )
        return unit.row not in self._rows_with_figures and not is_header

    @cached_property
    def note(self) -> _Unit | None:
        """The unit below every figure, as in "Note: in thousands of soles"."""
        last = max(self._rows_with_figures, default=0)
        return next((u for u in self.units if u.row > last and u.scale), None)


class _Block:
    """The figures of a table that come from one sheet."""

    def __init__(
        self, table: Table, labels: list[str], sheet: _Sheet, rows: dict[Position, int]
    ):
        self.sheet = sheet
        self._table = table
        self._labels = labels
        # The row of the table for each figure.
        self._rows = rows
        self._columns = {column for _, column in rows}
        self._unit_columns: dict[int, list[str]] = {}

    def find_lost_units(self) -> Iterator[tuple[Position, _Unit]]:
        """Return the figures with a scale that the table does not say."""
        if not any(unit.scale for unit in self.sheet.units):
            return
        above = {column: self._find_above(column) for column in self._columns}
        for figure, number in self._rows.items():
            cell = self.sheet.cells.get(figure)
            # A zero is the same in every scale.
            if not cell or not cell.value or _is_changed(cell):
                continue
            unit = self._find_unit(figure, *above[figure[1]])
            if unit and unit.scale and not self._row_says(number, unit.scale):
                yield figure, unit

    def _find_above(self, column: int) -> tuple[list[_Unit], list[int]]:
        """Return the units that can be over a figure of that column, and their rows.

        They are in its column, or on the left of the table, as a title.
        """
        first = min(self._columns)
        units = [
            unit
            for unit in self.sheet.units
            if unit.first_column <= column <= unit.last_column
            or (unit.first_column < first and self.sheet.is_title(unit, column))
        ]
        return units, [unit.row for unit in units]

    def _find_unit(
        self, figure: Position, above: list[_Unit], rows: list[int]
    ) -> _Unit | None:
        """Return the nearest unit: in the row, over the figure, or in a note below."""
        row, column = figure
        for unit in reversed(self.sheet.by_row.get(row, ())):
            if unit.first_column < column:
                return unit
        before = bisect_left(rows, row)
        return above[before - 1] if before else self.sheet.note

    def _row_says(self, number: int, scale: int) -> bool:
        if self._names_say(scale):
            return True
        labels = [self._table.rows[number][name] for name in self._labels]
        with_scale = [v for v in labels if _is_text(v) and says_scale(v.value, scale)]
        if with_scale:
            return not all(_is_only_title(label, labels) for label in with_scale)
        # The column of the units has another one here, such as "Number".
        row = self._table.rows[number]
        return any(
            not is_blank(text := row[name].value) and not _has_scale(text)
            for name in self._find_unit_columns(scale)
        )

    def _names_say(self, scale: int) -> bool:
        names = [self._table.name, *self._table.columns]
        return any(name_says_scale(name, scale) for name in names)

    def says(self, scale: int) -> bool:
        return self._names_say(scale) or bool(self._find_unit_columns(scale))

    def find_problem(self, figure: Position, unit: _Unit) -> str:
        """Tell how the row of a figure loses its unit.

        It can have no unit, or be "soles" and cite "Thousands of soles".
        """
        row = self._table.rows[self._rows[figure]]
        labels = [label for name in self._labels if _is_text(label := row[name])]
        if any(says_scale(label.value, unit.scale) for label in labels):
            return _ONLY_IN_TITLE
        origin = f"{self.sheet.name}!{unit.coordinate}"
        is_wrong = any(
            origin in label.origins and is_unit_of(label.value, unit.text)
            for label in labels
        )
        return _WITHOUT_SCALE if is_wrong else _LOST

    def _find_unit_columns(self, scale: int) -> list[str]:
        """Return the columns of labels that say a scale in some row of this sheet."""
        if scale not in self._unit_columns:
            rows = [self._table.rows[number] for number in set(self._rows.values())]
            self._unit_columns[scale] = [
                name
                for name in self._labels
                if any(
                    isinstance(text, str) and says_scale(text, scale)
                    for text in {row[name].value for row in rows}
                )
            ]
        return self._unit_columns[scale]

    def is_of_others(
        self, unit: _Unit, figures: list[Position], others: list["_Block"]
    ) -> bool:
        """Tell whether a unit is the one of another table of the same sheet.

        That table is between the unit and the headers of this one, or it is in other
        columns and says that unit.
        """
        first = min(row for row, _ in figures)
        top = min(_find_next(self._header_rows, unit.row) or first, first)
        columns = {column for _, column in figures}
        return any(
            (_find_next(other._figure_rows, unit.row) or top) < top
            or (columns.isdisjoint(other._columns) and other.says(unit.scale))
            for other in others
        )

    @cached_property
    def _figure_rows(self) -> list[int]:
        return sorted({row for row, _ in self._rows})

    @cached_property
    def _header_rows(self) -> list[int]:
        """The rows of the sheet that the labels cite, in order."""
        numbers = set(self._rows.values())
        origins = {
            origin
            for number in numbers
            for name in self._labels
            for origin in self._table.rows[number][name].origins
        }
        cells = group_by_sheet(origins).get(self.sheet.name, ())
        return sorted({row for row, _ in cells})

    def describe(self, unit: _Unit, figures: list[Position]) -> str:
        row, column = min(figures)
        cell = f"{self.sheet.name}!{get_column_letter(column)}{row}"
        more = f" and {len(figures) - 1:,} more" if len(figures) > 1 else ""
        return (
            f"Table {quote(self._table.name)}: "
            f"{quote(f'{self.sheet.name}!{unit.coordinate}')} is {quote(unit.text)}, "
            f"for {quote(cell)}{more}"
        )


def _read_blocks(table: Table, sheets: dict[str, _Sheet]) -> Iterator[_Block]:
    by_sheet: dict[str, dict[Position, int]] = defaultdict(dict)
    found: dict[str, dict[tuple[str, Position], int]] = defaultdict(dict)
    for (name, number), place in find_figures(table).items():
        found[name][place] = number
    for name in list(found):
        # With one row for each year, the years look like figures.
        if all(
            is_period(table.rows[number][name].value) for number in found[name].values()
        ):
            del found[name]
    for places in found.values():
        for (sheet, position), number in places.items():
            by_sheet[sheet][position] = number
    labels = [name for name in table.columns if name not in found]
    for sheet, rows in by_sheet.items():
        if sheet in sheets:
            yield _Block(table, labels, sheets[sheet], rows)


def _find_next(rows: list[int], row: int) -> int | None:
    """Return the first of some sorted rows that is below another one."""
    place = bisect_right(rows, row)
    return rows[place] if place < len(rows) else None


def _is_text(label: Value) -> bool:
    return isinstance(label.value, str)


def _is_only_title(label: Value, labels: list[Value]) -> bool:
    """Tell whether a label is a whole title, and another one is only its unit."""
    return any(
        _is_text(other) and is_title_with_unit(label.value, other.value)
        for other in labels
    )


def _is_changed(cell: Cell) -> bool:
    """Tell whether Excel divides the number, or shows it as a percentage."""
    return find_divisor(cell.number_format) > 1 or is_percent_format(cell.number_format)


def _has_scale(text: CellValue) -> bool:
    return isinstance(text, str) and any(says_scale(text, scale) for scale in SCALES)
