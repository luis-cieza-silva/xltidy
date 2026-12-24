"""Describe the content that Excel hides, and tell whether it looks useful.

Reports often hide earlier periods of the same table, only to print less. They also
hide auxiliary calculations. Nothing here decides: it gives a hint to whoever does.
"""

from collections.abc import Callable, Iterable
from dataclasses import dataclass

from openpyxl.utils import get_column_letter

from xltidy._conversions import is_blank
from xltidy.book import CellType, Sheet, Visibility

Position = tuple[int, int]

# A hidden block continues the table if most of its numbers are in the same rows (or
# columns) as those of the visible line next to it, and in at least half of them.
_MIN_INSIDE = 0.8
_MIN_COVERED = 0.5


@dataclass(frozen=True, slots=True)
class HiddenBlock:
    # "the whole sheet", "columns B:F" or "row 7".
    where: str
    cells: int
    # The first cell with content, such as "B4".
    first: str
    # It is next to the visible table, with its numbers in the same places.
    looks_like_table: bool = False

    def describe(self) -> str:
        count = "1 cell" if self.cells == 1 else f"{self.cells:,} cells"
        if self.looks_like_table:
            count += ", similar to the visible table next to it"
        return f"{self.where}, from {self.first}: {count}"


def find_hidden(
    sheet: Sheet, only: Iterable[Position] | None = None
) -> list[HiddenBlock]:
    """Return the hidden blocks with content, or with the content in `only`."""
    return [block for block, _ in group_hidden(sheet, only)]


def group_hidden(
    sheet: Sheet,
    only: Iterable[Position] | None = None,
    table: set[Position] | None = None,
) -> list[tuple[HiddenBlock, set[Position]]]:
    """Return the hidden blocks, each with its cells.

    With `table`, a block is only compared with the visible lines that have a number
    in those cells.
    """
    is_hidden_sheet = sheet.visibility is not Visibility.VISIBLE
    if only is None:
        only = (
            position
            for position, cell in sheet.cells.items()
            if not is_blank(cell.value) or cell.type is CellType.NOT_CALCULATED
        )
    positions = {p for p in only if is_hidden_sheet or sheet.hides(*p)}
    if not positions:
        return []
    if is_hidden_sheet:
        first = _name(*min(positions))
        return [(HiddenBlock("the whole sheet", len(positions), first), positions)]

    # A cell in a hidden row and a hidden column counts only with the column.
    in_columns = {p for p in positions if p[1] in sheet.hidden_columns}
    in_rows = {(column, row) for row, column in positions - in_columns}
    numbers = [p for p, cell in sheet.cells.items() if cell.type is CellType.NUMBER]
    by_column = _group(p for p in numbers if p[0] not in sheet.hidden_rows)
    by_row = _group(
        (column, row) for row, column in numbers if column not in sheet.hidden_columns
    )
    if table is not None:
        used = table.intersection(numbers)
        lines = {column for _, column in used} | sheet.hidden_columns
        by_column = {line: by_column[line] for line in lines & by_column.keys()}
        lines = {row for row, _ in used} | sheet.hidden_rows
        by_row = {line: by_row[line] for line in lines & by_row.keys()}
    return [
        *_find_blocks(
            _group(in_columns),
            sheet.hidden_columns,
            by_column,
            "column",
            get_column_letter,
        ),
        *_find_blocks(_group(in_rows), sheet.hidden_rows, by_row, "row", str),
    ]


def _name(row: int, column: int) -> str:
    return f"{get_column_letter(column)}{row}"


def _group(positions: Iterable[Position]) -> dict[int, set[int]]:
    """Return the places of each line, which is the second number of a position."""
    lines: dict[int, set[int]] = {}
    for place, line in positions:
        lines.setdefault(line, set()).add(place)
    return lines


def _find_blocks(
    content: dict[int, set[int]],
    hidden: set[int],
    numbers: dict[int, set[int]],
    kind: str,
    name: Callable[[int], str],
) -> list[tuple[HiddenBlock, set[Position]]]:
    """Group consecutive hidden lines, which are all rows or all columns."""
    blocks = []
    for first, last in join_consecutive(hidden):
        lines = range(first, last + 1)
        places = [(place, line) for line in lines for place in content.get(line, ())]
        if not places:
            continue
        # The numbers of all the lines together: the oldest years can have fewer.
        inside = set().union(*(numbers.get(line, ()) for line in lines))
        continues = any(
            _is_like(inside, numbers.get(line, set())) for line in (first - 1, last + 1)
        )
        where = f"{kind} {name(first)}"
        if first != last:
            where = f"{kind}s {name(first)}:{name(last)}"
        place, line = min(places)
        first_cell = _name(place, line) if kind == "column" else _name(line, place)
        block = HiddenBlock(where, len(places), first_cell, continues)
        if kind == "row":
            places = [(row, column) for column, row in places]
        blocks.append((block, set(places)))
    return blocks


def _is_like(block: set[int], line: set[int]) -> bool:
    shared = len(block & line)
    return bool(shared) and (
        shared >= _MIN_INSIDE * len(block) and shared >= _MIN_COVERED * len(line)
    )


def join_consecutive(numbers: Iterable[int]) -> list[tuple[int, int]]:
    """Turn {1, 2, 3, 7} into [(1, 3), (7, 7)]."""
    groups: list[tuple[int, int]] = []
    for number in sorted(numbers):
        if groups and number == groups[-1][1] + 1:
            groups[-1] = (groups[-1][0], number)
        else:
            groups.append((number, number))
    return groups
