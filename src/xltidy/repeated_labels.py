"""Find rows with the same labels and other figures, if the file tells them apart.

A table that loses the year has two rows for Lima with other sales. Both figures are
right, and nobody can know which one is of which year. A list can repeat its labels on
purpose, such as two sales of a day, but then nothing in the file tells them apart.
"""

from bisect import bisect_right
from collections import Counter, defaultdict
from collections.abc import Iterable, Iterator
from dataclasses import dataclass
from functools import cached_property

from openpyxl.utils import get_column_letter

from xltidy._conversions import is_blank, is_mark
from xltidy._dates import is_period
from xltidy.book import Cell, CellType, CellValue, Sheet
from xltidy.coverage_check import Position
from xltidy.mixed_check import Place, find_figures
from xltidy.report import Report, quote
from xltidy.result import Correction, Result, Table

_REPEATED = (
    "These rows have the same labels and other figures, and the file has a text that "
    "tells them apart. Add a column with that text, such as the year or the group, and "
    "cite its cell. If a column has only a part of it, use the whole text."
)

_MAX_SHOWN = 3
# No report has so many groups inside others.
_MAX_LEVELS = 20

# What a text is for a figure: its header, a label, a heading over its row, or the name
# of its sheet. A label also has its column. With more than one, they are counted from
# the nearest to the figure.
_HEADER, _LABEL, _HEADING, _SHEET = "header", "label", "heading", "sheet"
_Kind = tuple[str, int, int]


class RepeatedLabels:
    """Look for repeated labels in the tables of a result."""

    def __init__(self, sheets: dict[str, Sheet], result: Result):
        self._sheets = sheets
        self._corrections = result.corrections
        self._places: dict[str, tuple[dict[int, Place], list[str]]] = {}
        self._used: dict[str, set[Position]] = defaultdict(set)
        for table in result.tables:
            figures = _find_columns(table, sheets)
            places: dict[int, Place] = {}
            for column in figures.values():
                places = column | places
                for sheet, position in column.values():
                    self._used[sheet].add(position)
            labels = [name for name in table.columns if name not in figures]
            self._places[table.name] = places, labels
        self._around: dict[str, _Around] = {}

    def check(
        self,
        table: Table,
        report: Report,
        *,
        joins_sheets: bool = False,
        has_groups: bool = True,
    ) -> None:
        """Warn about a table, without what another check already says of it.

        With `joins_sheets`, it does not compare rows of other sheets. Without
        `has_groups`, it does not look at the groups of the rows.
        """
        places, labels = self._places[table.name]
        rows: dict[tuple, list[int]] = defaultdict(list)
        for number, (sheet, _) in places.items():
            if sheet in self._sheets:
                values = [table.rows[number][name].value for name in labels]
                key = tuple((type(value), value) for value in values)
                rows[(sheet if joins_sheets else None, *key)].append(number)
        example, count = "", 0
        for (_, *key), numbers in rows.items():
            if len(numbers) < 2:
                continue
            said = {_simplify(value) for _, value in key if value is not None}
            pair = self._find_pair([places[n] for n in numbers], said, has_groups)
            if pair:
                count += len(numbers)
                example = example or self._describe(*pair, said, has_groups)
        if count:
            report.warn(
                _REPEATED,
                f"Table {quote(table.name)}, {count:,} of its {len(table.rows):,} "
                f"rows, such as the ones of {example}",
                weight=count,
                is_doubtful=True,
            )

    def _find_pair(
        self, places: list[Place], said: set[str], has_groups: bool
    ) -> tuple[Place, Place] | None:
        """Return two figures with the same labels that the file tells apart."""
        first: dict[_Kind, tuple[Place, str]] = {}
        counts: Counter[_Kind] = Counter()
        for place in places:
            for kind, (text, _) in self._look_around(place, has_groups).items():
                other, known = first.setdefault(kind, (place, text))
                if text != known:
                    return other, place
                counts[kind] += 1
        for kind, (place, text) in first.items():
            # It is only in some rows. A label can say it already, as the day of
            # several sales that is written once.
            if counts[kind] < len(places) and text not in said:
                other = next(
                    p for p in places if kind not in self._look_around(p, has_groups)
                )
                return place, other
        return None

    def _look_around(
        self, place: Place, has_groups: bool
    ) -> dict[_Kind, tuple[str, Position | None]]:
        """Return what the file says of a figure, and where."""
        name, position = place
        if name not in self._around:
            self._around[name] = _Around(
                self._sheets[name], self._used[name], self._corrections
            )
        around = self._around[name]
        found = {
            kind: (around.texts[cell], cell)
            for kind, cell in around.find(position)
            if has_groups or kind[0] == _HEADER or cell[0] == position[0]
        }
        found[_SHEET, 0, 0] = _simplify(name), None
        return found

    def _describe(
        self, one: Place, other: Place, said: set[str], has_groups: bool
    ) -> str:
        first = self._look_around(one, has_groups)
        second = self._look_around(other, has_groups)
        cells = quote(_name(*one)), quote(_name(*other))
        found = []
        for kind in [*first, *(kind for kind in second if kind not in first)]:
            here, there = first.get(kind), second.get(kind)
            if kind[0] == _SHEET or (here and there and here[0] == there[0]):
                continue
            if here and there:
                found.append(
                    f"{self._show(one, here[1])} and {self._show(other, there[1])}"
                )
            elif (here or there)[0] not in said:
                place, cell = (one, here[1]) if here else (other, there[1])
                found.append(
                    f"{self._show(place, cell)}, only for {quote(_name(*place))}"
                )
        del found[_MAX_SHOWN:]
        if one[0] != other[0]:
            found.append(f"their sheets are {quote(one[0])} and {quote(other[0])}")
        return f"{cells[0]} and {cells[1]}: {'; '.join(found)}"

    def _show(self, place: Place, position: Position) -> str:
        cell = self._sheets[place[0]].cells[position]
        return f"{quote(_name(place[0], position))} is {quote(_as_text(cell.value))}"


class _Around:
    """The texts of a sheet that say what a figure is.

    `used` has the figures of the tables. They are never a text, even if the file saves
    them as one, or if they look like a year.
    """

    def __init__(
        self, sheet: Sheet, used: set[Position], corrections: Iterable[Correction]
    ):
        self._sheet = sheet
        # The texts and the periods, as they are compared.
        self.texts: dict[Position, str] = {}
        self._figures: set[Position] = set(used)
        for position, cell in sheet.cells.items():
            if position in used or is_blank(cell.value) or is_mark(cell.value):
                continue
            if is_period(cell.value) or _is_text(cell):
                self.texts[position] = _simplify(cell.value, corrections)
            else:
                self._figures.add(position)
        self._rows_with_figures = {row for row, _ in self._figures}
        self._figure_rows: dict[int, set[int]] = defaultdict(set)
        for row, column in self._figures:
            self._figure_rows[column].add(row)
        self._by_row: dict[int, list[int]] = defaultdict(list)
        for row, column in sorted(self.texts):
            self._by_row[row].append(column)
        # A text before the first number is not over any of them. Without figures of a
        # table after it, a row is a heading.
        self._first_number = min(self._figure_rows)
        self._first_figure = min(column for _, column in used)
        self._headers: dict[int, tuple[list[int], list[list[Position]]]] = {}
        self._labels: dict[int, dict[int, _Label]] = {}

    @cached_property
    def _merged(self) -> dict[int, list[tuple[int, int]]]:
        """The columns of the merged cells of each row with a text."""
        merged = defaultdict(list)
        for block in self._sheet.merged:
            if (block.first_row, block.first_column) in self.texts:
                columns = block.first_column, block.last_column
                merged[block.first_row].append(columns)
        return merged

    def find(self, position: Position) -> Iterator[tuple[_Kind, Position]]:
        row, column = position
        for number, cell in enumerate(self._find_headers(row, column)):
            yield (_HEADER, 0, number), cell
        if column not in self._labels:
            self._labels[column] = self._read_labels(column)
        label = self._labels[column].get(row)
        heading, levels, known = label.heading if label else None, 0, set()
        in_column: Counter[int] = Counter()
        while label and levels < _MAX_LEVELS:
            other = label.cell[1]
            yield (_LABEL, other, in_column[other]), label.cell
            in_column[other] += 1
            known.add(label.cell)
            levels += label.cell[0] != row
            label = label.above
        if heading and heading not in known:
            yield (_HEADING, 0, 0), heading

    # Headers

    def _find_headers(self, row: int, column: int) -> list[Position]:
        """Return the texts over a figure, from the nearest one."""
        if column not in self._headers:
            found = list(self._read_headers(column))
            self._headers[column] = [r for r, _ in found], [h for _, h in found]
        rows, headers = self._headers[column]
        place = bisect_right(rows, row)
        return headers[place - 1] if place else []

    def _read_headers(self, column: int) -> Iterator[tuple[int, list[Position]]]:
        """Return the first figure below each header of a column, and the header."""
        figures = self._figure_rows[column]
        headers, fillers, is_open = [], [], False
        for row in sorted(figures | self._by_row.keys()):
            if row in figures:
                if is_open:
                    yield row, headers[::-1]
                fillers, is_open = [], False
                continue
            cell, is_over = self._find_header(row, column)
            if cell and is_over:
                headers = [*(headers if is_open else []), *fillers, cell]
                fillers, is_open = [], True
            elif cell:
                fillers.append(cell)

    def _find_header(self, row: int, column: int) -> tuple[Position | None, bool]:
        """Return the text over a column in a row, and if it is surely over it.

        A year can be only over the first of its months, without a merged cell. It
        counts if there is another header below it.
        """
        if (row, column) in self.texts:
            # A year in the row of other figures is a figure too, such as 1,990 sales.
            cell = self._sheet.cells[row, column]
            is_number = cell.type is CellType.NUMBER and row in self._rows_with_figures
            return (None if is_number else (row, column)), True
        for first, last in self._merged.get(row, ()):
            if first <= column <= last:
                return (row, first), True
        if row in self._rows_with_figures:
            return None, False
        columns = self._by_row[row]
        place = bisect_right(columns, column)
        if place and columns[place - 1] >= self._first_number:
            return (row, columns[place - 1]), False
        return None, False

    # Labels

    def _read_labels(self, column: int) -> dict[int, "_Label"]:
        """Return the last label of each row, before a column.

        A label is in the group of the ones before it, and also of one over it, if it
        has a bigger indent or is more to the right. A row with nothing over the figures
        is a heading for the ones below it.
        """
        labels, last, heading = {}, None, None
        for row in sorted(self._by_row):
            texts = self._by_row[row]
            columns = [c for c in texts if c < column]
            for other in columns:
                cell = self._sheet.cells[row, other]
                text = str(cell.value)
                depth = other, cell.indent + len(text) - len(text.lstrip())
                while last and last.depth >= depth:
                    last = last.above
                last = _Label((row, other), depth, last, heading)
            if not columns:
                continue
            labels[row] = last
            if row not in self._rows_with_figures and texts[-1] < self._first_figure:
                heading = row, texts[0]
        return labels


@dataclass(frozen=True, slots=True)
class _Label:
    """A label of a row, and the one of its group."""

    cell: Position
    # Its column, and its indent there.
    depth: tuple[int, int]
    above: "_Label | None"
    heading: Position | None


def _find_columns(
    table: Table, sheets: dict[str, Sheet]
) -> dict[str, dict[int, Place]]:
    """Return the cell of each figure, for each column of a table with figures."""
    figures: dict[str, dict[int, Place]] = defaultdict(dict)
    for (name, number), place in find_figures(table).items():
        figures[name][number] = place
    for name in list(figures):
        # With one row for each year, the years look like figures, and so do the codes.
        if all(is_period(table.rows[n][name].value) for n in figures[name]):
            del figures[name]
    codes = {name for name in figures if _is_code(name, figures, sheets)}
    return {name: places for name, places in figures.items() if name not in codes}


def _is_code(
    name: str, figures: dict[str, dict[int, Place]], sheets: dict[str, Sheet]
) -> bool:
    """Tell whether a column of numbers is a label, such as the code of a product.

    In the file, it is the first thing of its row, and the figures are after it.
    """
    others = [column for other, column in figures.items() if other != name]
    count = 0
    for number, (sheet, (row, column)) in figures[name].items():
        places = [other[number] for other in others if number in other]
        is_before = any(s == sheet and r == row and c > column for s, (r, c) in places)
        cells = sheets[sheet].cells if is_before and sheet in sheets else {}
        before = (cells.get((row, c)) for c in range(1, column))
        count += bool(cells) and not any(
            cell and (_is_text(cell) or is_period(cell.value)) for cell in before
        )
    return count * 2 > len(figures[name])


def _is_text(cell: Cell) -> bool:
    """Tell whether a cell is a text, and not a number that the file saves as one."""
    return cell.type is CellType.TEXT and (
        any(c.isalpha() for c in cell.value) or not any(c.isdigit() for c in cell.value)
    )


def _simplify(value: CellValue, corrections: Iterable[Correction] = ()) -> str:
    text = _as_text(value)
    for correction in corrections:
        text = correction.apply(text)
    return " ".join(text.split()).casefold()


def _as_text(value: CellValue) -> str:
    """Return 2024 for 2024.0, which is how an .xls saves it."""
    is_whole = isinstance(value, float) and value.is_integer()
    return str(int(value) if is_whole else value)


def _name(sheet: str, position: Position) -> str:
    row, column = position
    return f"{sheet}!{get_column_letter(column)}{row}"
