"""Find the sheets that have the same layout, and tell what changes between them.

Reports often repeat a table in many sheets, such as one for each year. Then it is
enough to read one of them whole, and only what changes in the others.

Every change is in the result, even if it is only the range of the figures that are not
the same. So what is not there is equal, and nothing is left out in silence.
"""

from collections import Counter, defaultdict
from collections.abc import Collection, Iterable
from dataclasses import dataclass
from enum import StrEnum

from openpyxl.utils import get_column_letter

from xltidy._conversions import is_blank
from xltidy._dates import is_period
from xltidy._shared import is_invisible
from xltidy.book import Cell, CellType, Range, Sheet, Visibility
from xltidy.hidden import join_consecutive

Position = tuple[int, int]

# Two sheets are similar if what changes is up to this part of what a sheet has.
_MAX_CHANGES = 0.25
# About what a cell needs besides its value: the coordinate and a separator.
_CELL_SIZE = 8
_FIGURE = object()


class Kind(StrEnum):
    VALUE = "value"
    OTHER_FIGURES = "other figures"
    NEW_FIGURES = "figures only here"
    EMPTY = "empty here"
    MARKS = "marks"
    MERGED = "merged only here"
    NOT_MERGED = "not merged here"
    HIDDEN = "hidden only here"
    NOT_HIDDEN = "not hidden here"


@dataclass(frozen=True, slots=True)
class Change:
    kind: Kind
    # Ranges, or rows and columns such as "5:7" and "B".
    places: list[str]
    # One of the cells, for a value or for marks. They are the same in all of them.
    cell: Cell | None = None


class _Contents:
    """The cells of a sheet that are not empty, and which numbers are labels."""

    def __init__(self, sheet: Sheet):
        self.cells = {
            position: cell
            for position, cell in sheet.cells.items()
            if cell.type is CellType.NOT_CALCULATED or not is_blank(cell.value)
        }
        numbers = {p for p, cell in self.cells.items() if cell.type is CellType.NUMBER}
        periods = {p for p in numbers if is_period(self.cells[p].value)}
        # A year is a label in a line of years, and a figure among other figures.
        self.labels = _find_in_lines_of(periods, periods, numbers)
        self.figures = numbers - self.labels
        self.keys = {
            position: _FIGURE if position in self.figures else (cell.type, cell.value)
            for position, cell in self.cells.items()
        }
        self.size = sum(map(self.measure, self.cells))

    def measure(self, position: Position) -> int:
        return len(str(self.cells[position].value)) + _CELL_SIZE

    def measure_changes(self, other: "_Contents") -> int:
        """Return about how much must be read to know this sheet, from another one."""
        changed = self.keys.items() - other.keys.items()
        gone = len(other.keys.keys() - self.keys.keys())
        return sum(self.measure(p) for p, _ in changed) + gone * _CELL_SIZE


def find_similar(sheets: Iterable[Sheet]) -> dict[str, Sheet]:
    """Return, by name, the sheets that are like another one, and that one.

    The others must be read whole. A sheet is one of them if it has its own layout, or
    if reading it whole saves more in the next ones.
    """
    # A recipe reads the visible sheets, so a hidden one is compared with them.
    contents = {
        sheet.name: (sheet, _Contents(sheet))
        for sheet in sorted(sheets, key=lambda s: s.visibility != Visibility.VISIBLE)
        if sheet.cells
    }
    similar: dict[str, Sheet] = {}
    # What must be read for each sheet, with the ones that are read whole until now.
    sizes = {name: content.size for name, (_, content) in contents.items()}
    names = list(contents)
    for index, name in enumerate(names):
        sheet, content = contents[name]
        rest = names[index + 1 :]
        extra = content.size - sizes[name]
        # The next ones can save about what this one changes, and not more than that.
        if name in similar and len(rest) * sizes[name] <= extra:
            continue
        found = {}
        for other in rest:
            size = contents[other][1].measure_changes(content)
            if size < sizes[other] and size <= contents[other][1].size * _MAX_CHANGES:
                found[other] = size
        if name in similar and sum(sizes[n] - found[n] for n in found) <= extra:
            continue
        similar.pop(name, None)
        similar |= dict.fromkeys(found, sheet)
        sizes |= found
    return similar


def compare_sheets(base: Sheet, sheet: Sheet) -> list[Change]:
    """Return everything that is not the same in a sheet, compared with another one."""
    before, now = _Contents(base), _Contents(sheet)
    in_both = {
        position
        for position in now.cells.keys() & before.cells.keys()
        if now.cells[position].type is before.cells[position].type is CellType.NUMBER
    }
    equal = {p for p in in_both if now.cells[p].value == before.cells[p].value}
    changed = in_both - equal
    # The figures change, so their range is enough. In a line where most numbers are the
    # same, such as one of codes, each change matters.
    values = changed & (now.labels | before.labels)
    values |= _find_in_lines_of(equal, changed, in_both)
    figures = changed - values

    new = now.figures - in_both
    values |= {
        position
        for position in now.cells.keys() - in_both - new
        if now.keys[position] != before.keys.get(position)
    }
    # A number alone is often a draft or a mistake, so its value says more.
    alone = {p for p in new if not _has_neighbor(p, new)}
    values |= alone
    new -= alone

    return [
        *_group_values(now, values),
        *_list_figures(figures, in_both),
        *_list_cells(Kind.NEW_FIGURES, new),
        *_list_cells(Kind.EMPTY, before.cells.keys() - now.cells.keys()),
        *_group_marks(before, now, values),
        *_compare_lines(base, sheet),
    ]


def join_ranges(positions: Collection[Position]) -> list[str]:
    """Return the ranges that cover exactly these cells, such as ["A1", "B2:C7"]."""
    return [_name_range(block) for block in _find_blocks(positions)]


def _find_blocks(positions: Collection[Position]) -> list[Range]:
    by_column = defaultdict(set)
    for row, column in positions:
        by_column[column].add(row)
    by_rows = defaultdict(set)
    for column, rows in by_column.items():
        for run in join_consecutive(rows):
            by_rows[run].add(column)
    return sorted(
        Range(first_row, first, last_row, last)
        for (first_row, last_row), columns in by_rows.items()
        for first, last in join_consecutive(columns)
    )


def _name_range(block: Range) -> str:
    first, _, last = str(block).partition(":")
    return first if first == last else str(block)


def _list_figures(changed: set[Position], numbers: set[Position]) -> list[Change]:
    """Return where the figures change, with the few that are the same among them.

    Two zeros in the middle of a table say nothing, and would cut it in many ranges.
    """
    places = []
    for block in _find_blocks(numbers):
        if inside := [position for position in changed if position in block]:
            rows, columns = zip(*inside, strict=True)
            places.append(Range(min(rows), min(columns), max(rows), max(columns)))
    if not places:
        return []
    return [Change(Kind.OTHER_FIGURES, [_name_range(place) for place in places])]


def _group_values(now: _Contents, positions: set[Position]) -> list[Change]:
    """Join the cells with the same value and marks, such as many "n.d."."""
    groups = defaultdict(list)
    for position in sorted(positions):
        cell = now.cells[position]
        # With the type, because 1 == True.
        groups[cell.type, cell.value, _read_marks(cell)].append(position)
    return [
        Change(Kind.VALUE, join_ranges(group), now.cells[group[0]])
        for group in groups.values()
    ]


def _group_marks(
    before: _Contents, now: _Contents, shown: set[Position]
) -> list[Change]:
    """Find the cells with another format. Those shown with their value have it."""
    groups = defaultdict(list)
    for position, cell in sorted(now.cells.items()):
        if position in shown:
            continue
        other = before.cells.get(position)
        marks = _read_marks(cell)
        if marks != (_read_marks(other) if other else _NO_MARKS):
            groups[marks].append(position)
    return [
        Change(Kind.MARKS, join_ranges(group), now.cells[group[0]])
        for group in groups.values()
    ]


def _compare_lines(base: Sheet, sheet: Sheet) -> list[Change]:
    """Compare what each sheet merges and hides."""
    changes = []
    for here, not_here, now, before in [
        (Kind.MERGED, Kind.NOT_MERGED, sheet.merged, base.merged),
        (Kind.HIDDEN, Kind.NOT_HIDDEN, sheet.hidden_rows, base.hidden_rows),
        (Kind.HIDDEN, Kind.NOT_HIDDEN, sheet.hidden_columns, base.hidden_columns),
    ]:
        for kind, places in [
            (here, set(now) - set(before)),
            (not_here, set(before) - set(now)),
        ]:
            if not places:
                continue
            if now is sheet.merged:
                names = [str(place) for place in sorted(places)]
            else:
                is_row = now is sheet.hidden_rows
                names = [
                    _name_lines(first, last, is_row)
                    for first, last in join_consecutive(places)
                ]
            changes.append(Change(kind, names))
    return changes


def _list_cells(kind: Kind, positions: Collection[Position]) -> list[Change]:
    return [Change(kind, join_ranges(positions))] if positions else []


_NO_MARKS = (False, 0, "General", False)


def _read_marks(cell: Cell) -> tuple[bool, int, str, bool]:
    return cell.bold, cell.indent, cell.number_format, is_invisible(cell)


def _find_in_lines_of(
    some: set[Position], wanted: set[Position], numbers: set[Position]
) -> set[Position]:
    """Return the wanted ones with a row or a column where most numbers are `some`."""
    found = set()
    for axis in (0, 1):
        count = Counter(position[axis] for position in some)
        total = Counter(position[axis] for position in numbers)
        found |= {p for p in wanted if count[p[axis]] * 2 > total[p[axis]]}
    return found


def _name_lines(first: int, last: int, is_row: bool) -> str:
    name = "row" if is_row else "column"
    ends = [str(n) if is_row else get_column_letter(n) for n in (first, last)]
    return f"{name} {ends[0]}" if first == last else f"{name}s {':'.join(ends)}"


def _has_neighbor(position: Position, positions: set[Position]) -> bool:
    row, column = position
    return not positions.isdisjoint(
        [(row - 1, column), (row + 1, column), (row, column - 1), (row, column + 1)]
    )
