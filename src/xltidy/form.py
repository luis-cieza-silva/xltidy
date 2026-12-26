"""Describe the form of a sheet: its header, its columns and its unit, not its figures.

Two files of a report have other figures every time. What must be the same, for a
script to read both, is where each column is and what it is called.
"""

import re
from collections import Counter, defaultdict
from collections.abc import Iterable
from dataclasses import dataclass, field
from datetime import datetime
from statistics import median

from openpyxl.utils import get_column_letter
from openpyxl.utils.datetime import to_excel

from xltidy._conversions import is_blank, is_mark
from xltidy._dates import (
    as_plain_date,
    hide_periods,
    is_period,
    simplify_letters,
)
from xltidy._shared import find_covered
from xltidy._units import find_unit_phrase, find_unit_scale
from xltidy.book import CellType, Range, Sheet

# Marks of a footnote at the end of a name: "[1]", "(2)", "1/" and "*".
_FOOTNOTE = re.compile(r"\s*(?:\[\w{1,2}\]|\(\d{1,2}\)|(?<!\w)\d{1,2}/|\*+)\s*$")
_NOT_A_WORD = re.compile(r"[^\w#%$€£+<>=]+")
# A row with this part of the usual figures of a row already has data.
_ENOUGH_FIGURES = 0.5
_ENOUGH_TEXTS = 0.6


@dataclass(frozen=True, slots=True)
class Column:
    index: int
    # From the top of the header to the bottom: ("Imports", "Amount").
    names: tuple[str, ...]

    @property
    def letter(self) -> str:
        return get_column_letter(self.index)

    @property
    def name(self) -> str:
        return " › ".join(self.names) or "(no header)"

    @property
    def group(self) -> tuple[str, ...]:
        """The names above the last one, which it can share with its neighbors."""
        return self.names[:-1]

    @property
    def key(self) -> str:
        """The name to look for it in another file, without what is only style."""
        return simplify(self._full_name)

    @property
    def exact_key(self) -> str:
        """The same, with which period it is: "sales 2024" and not "sales #"."""
        return _NOT_A_WORD.sub(" ", simplify_letters(self._full_name)).strip()

    @property
    def _full_name(self) -> str:
        return " ".join(_FOOTNOTE.sub("", name) for name in self.names)


@dataclass(slots=True)
class Form:
    sheet: str
    columns: list[Column] = field(default_factory=list)
    titles: list[str] = field(default_factory=list)
    # The first and the last row of the header, or None if there is none.
    header: tuple[int, int] | None = None
    first_data_row: int | None = None
    unit: str | None = None
    scale: int | None = None
    # What the rows are, simplified, and as they are written.
    row_labels: dict[str, str] = field(default_factory=dict)
    # There is another table below, with its own header, that is not described.
    has_more_tables: bool = False

    @property
    def is_table(self) -> bool:
        """Tell whether it has columns to compare. A sheet of notes has only one."""
        return len(self.columns) > 1

    @property
    def has_header(self) -> bool:
        return any(column.names for column in self.columns)


def simplify(text: str) -> str:
    """Leave out capital letters, accents, punctuation and which period it is."""
    return _NOT_A_WORD.sub(" ", hide_periods(text)).strip()


class _Cells:
    """What Excel shows in the cells of a sheet, with the merged ranges."""

    def __init__(self, sheet: Sheet):
        covered = set(find_covered(sheet))
        self.rows: dict[int, dict[int, object]] = defaultdict(dict)
        self.numbers: dict[int, list[float]] = defaultdict(list)
        for (row, column), cell in sorted(sheet.cells.items()):
            if (row, column) in covered:
                continue
            if cell.type is not CellType.NOT_CALCULATED and is_blank(cell.value):
                continue
            self.rows[row][column] = cell.value
            if cell.type in (CellType.NUMBER, CellType.NOT_CALCULATED):
                self.numbers[row].append(cell.value)
        self._merged = {
            (block.first_row, block.first_column): block for block in sheet.merged
        }
        self.columns = {column for row in self.rows.values() for column in row}

    def find_merged(self, row: int, column: int) -> Range | None:
        return self._merged.get((row, column))

    def count_figures(self, row: int) -> int:
        """Count the numbers that are not years or the number of each column."""
        numbers = self.numbers.get(row, [])
        if None in numbers:
            return len(numbers)
        if sum(map(is_period, numbers)) * 2 > len(numbers):
            return 0
        return 0 if self.only_counts_columns(row) else len(numbers)

    def only_counts_columns(self, row: int) -> bool:
        """Tell whether a row is 1, 2, 3..., to name the columns by their number."""
        numbers = self.numbers.get(row, [])
        if (
            len(numbers) < 3
            or None in numbers
            or len(numbers) * 2 < len(self.rows[row])
        ):
            return False
        steps = {b - a for a, b in zip(numbers, numbers[1:], strict=False)}
        return steps == {1} and numbers[0] in (0, 1, 2)


def describe(sheet: Sheet) -> Form | None:
    """Return the form of a sheet, or None if it is empty."""
    cells = _Cells(sheet)
    if not cells.rows:
        return None
    first_data = _find_first_data_row(cells)
    above = [row for row in cells.rows if row < first_data]
    titles, header = _divide(cells, above, first_data)
    form = Form(
        sheet.name,
        titles=[_as_text(next(iter(cells.rows[row].values()))) for row in titles],
        header=(header[0], header[-1]) if header else None,
        first_data_row=first_data if first_data in cells.rows else None,
    )
    data = [row for row in cells.rows if row >= first_data]
    labels = _find_label_columns(cells, data)
    lines = [row for row in header if not cells.only_counts_columns(row)]
    names = _name_columns(cells, lines, labels)
    figures = Counter(
        column
        for row in data
        for column, value in cells.rows[row].items()
        if isinstance(value, int | float) and not isinstance(value, bool) and value
    )
    # Without a name, only the labels on the left and the columns of figures are part of
    # the table. The others are a space, have a note or repeat the labels to print them.
    form.columns = [
        Column(column, names.get(column, ()))
        for column in sorted(cells.columns)
        if names.get(column)
        or column in labels
        or figures[column] > len(data) * _ENOUGH_FIGURES
    ]
    form.row_labels = {
        simplify(text): _as_text(text)
        for row in data
        for column, text in cells.rows[row].items()
        if column in labels and isinstance(text, str) and simplify(text)
    }
    form.has_more_tables = any(_is_header(cells, row, labels, form) for row in data)
    header_texts = [name for column in form.columns for name in column.names]
    for text in [*form.titles, *header_texts]:
        if scale := find_unit_scale(text):
            form.unit, form.scale = find_unit_phrase(text) or text, scale
            break
    return form


def _find_first_data_row(cells: _Cells) -> int:
    figures = {row: n for row in cells.rows if (n := cells.count_figures(row))}
    if figures:
        enough = max(1, median(figures.values()) * _ENOUGH_FIGURES)
        first = next(row for row, count in figures.items() if count >= enough)
        return _find_incomplete_rows(cells, first)
    # Only texts: the header is the first row that is about as long as the longest.
    longest = max(map(len, cells.rows.values()))
    rows = list(cells.rows)
    header = next(
        index
        for index, row in enumerate(rows)
        if len(cells.rows[row]) >= longest * _ENOUGH_TEXTS
    )
    return rows[header + 1] if header + 1 < len(rows) else rows[header] + 1


def _find_incomplete_rows(cells: _Cells, first: int) -> int:
    """Return the first row with data, also if most of its figures are missing."""
    left = min(cells.columns)
    for row in sorted((row for row in cells.rows if row < first), reverse=True):
        values = cells.rows[row]
        if list(values) == [left]:
            # The name of a group of rows, or a title.
            continue
        rest = [values[column] for column in sorted(values)]
        while rest and isinstance(rest[0], str) and not is_mark(rest[0]):
            rest.pop(0)
        texts = [value for value in rest if isinstance(value, str)]
        has_figures = cells.count_figures(row) > 0
        if (
            not rest
            or len(rest) == len(values)
            or not (has_figures or len(texts) == len(rest))
            or not all(
                is_mark(text) or (has_figures and not _FOOTNOTE.sub("", text))
                for text in texts
            )
        ):
            break
        first = row
    return first


def _divide(
    cells: _Cells, above: list[int], first_data: int
) -> tuple[list[int], list[int]]:
    """Divide the rows above the data in titles and header."""
    titles = []
    for row in above:
        if not _is_title(cells, row):
            break
        titles.append(row)
    header = above[len(titles) :]
    # The name of the first group of rows is not a line of the header.
    first = min(cells.columns)
    while len(header) > 1 and set(cells.rows[header[-1]]) == {first}:
        header.pop()
    if not header and titles and titles[-1] == first_data - 1:
        block = cells.find_merged(titles[-1], first)
        if block is None and len(cells.columns) == 1:
            header.append(titles.pop())
    return titles, header


def _is_title(cells: _Cells, row: int) -> bool:
    """Tell whether a row is a title: one text, that can be repeated to print it."""
    values = cells.rows[row]
    if len({_as_title(value) for value in values.values()}) > 1:
        return False
    if len(values) > 1:
        return True
    [column] = values
    block = cells.find_merged(row, column)
    width = max(cells.columns) - min(cells.columns) + 1
    is_wide = block and (block.last_column - block.first_column + 1) * 2 > width
    return column == min(cells.columns) or bool(is_wide)


def _is_header(cells: _Cells, row: int, labels: set[int], form: Form) -> bool:
    """Tell whether a row among the data has names for most of the columns."""
    if cells.numbers.get(row):
        return False
    names = [
        simplify(value)
        for column, value in cells.rows[row].items()
        if column not in labels and isinstance(value, str) and not is_mark(value)
    ]
    others = len(form.columns) - len(labels)
    # The same text in every column says that there are no figures.
    return len(names) >= max(2, others * _ENOUGH_FIGURES) and len(set(names)) > 1


def _find_label_columns(cells: _Cells, data: list[int]) -> set[int]:
    """Return the columns on the left whose data is mostly text."""
    texts, all_values = Counter(), Counter()
    for row in data:
        for column, value in cells.rows[row].items():
            all_values[column] += 1
            texts[column] += isinstance(value, str)
    labels = set()
    for column in sorted(all_values):
        if texts[column] * 2 <= all_values[column]:
            break
        labels.add(column)
    return labels


def _name_columns(
    cells: _Cells, header: list[int], labels: set[int]
) -> dict[int, tuple[str, ...]]:
    """Return the names of each column, from the top to the bottom.

    A name above several columns is often only in the first one, merged or not.
    """
    lines: dict[int, dict[int, str]] = {row: {} for row in header}
    merged = set()
    for row in header:
        for column, value in cells.rows[row].items():
            block = cells.find_merged(row, column)
            last_row = block.last_row if block else row
            last = min(block.last_column, max(cells.columns)) if block else column
            for line in header:
                if row <= line <= last_row:
                    for covered in range(column, last + 1):
                        lines[line][covered] = _as_text(value)
                        if block:
                            merged.add((line, covered))
    names = {}
    # The names that go on to the right, by line of the header.
    open_names: dict[int, str] = {}
    for column in range(min(cells.columns), max(cells.columns) + 1):
        for number, row in enumerate(header):
            text = lines[row].get(column)
            is_new = column in cells.rows[row]
            # Another name above starts another group, so the ones below end. They also
            # end with a merged range above.
            if is_new or (text is None and (row, column - 1) in merged):
                for below in header[number:]:
                    open_names.pop(below, None)
            if is_new and column not in labels and (row, column) not in merged:
                open_names[row] = text
        # Only a column with a name of its own is below the others.
        has_own = any(column in lines[row] for row in header)
        found = []
        for number, row in enumerate(header):
            text = lines[row].get(column)
            has_more = any(column in lines[below] for below in header[number + 1 :])
            if text is None and has_own and has_more:
                text = open_names.get(row)
            if text and (not found or found[-1] != text):
                found.append(text)
        if found:
            names[column] = tuple(found)
    return names


def _as_text(value: object) -> str:
    return " ".join(str(as_plain_date(value)).split())


def _as_title(value: object) -> object:
    """Return the same for a date and for the number that Excel keeps for it."""
    if isinstance(value, datetime):
        return to_excel(value)
    return value if isinstance(value, int | float) else _as_text(value)


def count_shared(some: Iterable[str], others: Iterable[str]) -> float:
    """Return the part that two lists have in common, from 0 to 1."""
    a, b = Counter(iter(some)), Counter(iter(others))
    total = max(a.total(), b.total())
    return (a & b).total() / total if total else 0.0
