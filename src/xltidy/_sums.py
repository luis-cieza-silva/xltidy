"""Find the numbers of a sheet that are the sum of the numbers next to them."""

from collections.abc import Iterator

from xltidy.book import CellType, Sheet

Position = tuple[int, int]

# A longer line is a list of data. This also keeps large sheets fast.
_MAX_PARTS = 500
_FLOAT_ERROR = 1e-12


def find_sums(
    sheet: Sheet, wanted: set[Position], totals: set[Position]
) -> dict[Position, tuple[Position, ...]]:
    """Return the wanted numbers that add up the cells next to them, and those cells."""
    numbers = {
        position: float(cell.value)
        for position, cell in sheet.cells.items()
        if cell.type is CellType.NUMBER and not isinstance(cell.value, bool)
    }
    return find_sums_of(numbers, wanted, totals)


def find_sums_of(
    numbers: dict[Position, float],
    wanted: set[Position],
    totals: set[Position],
    *,
    max_with_signs: int = _MAX_PARTS,
) -> dict[Position, tuple[Position, ...]]:
    """Return the wanted numbers that add up the ones next to them, and those ones.

    The parts are in the same row or column, and start next to the total. If there are
    subtotals between them, such as those in `totals`, they do not count twice.

    In a line with both signs, nothing stops a sum before the end. With many wanted
    numbers, `max_with_signs` keeps it fast.
    """
    lines = _Lines(numbers)
    found: dict[Position, tuple[Position, ...]] = {}
    left = {position for position in wanted if numbers.get(position)}
    # The first time with every number, and then without the known subtotals.
    subtotals: set[Position] = set()
    while left:
        new = {}
        for position in left:
            for line in lines.next_to(position):
                if parts := _add_up(numbers, position, line, subtotals, max_with_signs):
                    new[position] = parts
                    break
        found |= new
        left -= new.keys()
        known = totals | found.keys()
        if known == subtotals:
            break
        subtotals = known
    return found


class _Line:
    """The numbers of a row or a column, in order."""

    def __init__(self) -> None:
        self.positions: list[Position] = []
        self.signs: set[bool] = set()

    def add(self, position: Position, number: float) -> int:
        """Add a number and return its place in the line."""
        self.positions.append(position)
        if number:
            self.signs.add(number > 0)
        return len(self.positions) - 1


class _Lines:
    def __init__(self, numbers: dict[Position, float]):
        self._rows: dict[int, _Line] = {}
        self._columns: dict[int, _Line] = {}
        self._places: dict[Position, tuple[int, int]] = {}
        for row, column in sorted(numbers):
            position, number = (row, column), numbers[row, column]
            self._places[position] = (
                self._rows.setdefault(row, _Line()).add(position, number),
                self._columns.setdefault(column, _Line()).add(position, number),
            )

    def next_to(self, position: Position) -> Iterator[tuple[list[Position], bool]]:
        """Return the numbers on each side, from the nearest one.

        The second value says if all the numbers of the line have the same sign.
        """
        row, column = position
        lines = self._rows[row], self._columns[column]
        for line, place in zip(lines, self._places[position], strict=True):
            has_one_sign = len(line.signs) < 2
            before = line.positions[max(0, place - _MAX_PARTS) : place]
            yield before[::-1], has_one_sign
            yield line.positions[place + 1 : place + 1 + _MAX_PARTS], has_one_sign


def _add_up(
    numbers: dict[Position, float],
    total: Position,
    line: tuple[list[Position], bool],
    subtotals: set[Position],
    max_with_signs: int,
) -> tuple[Position, ...]:
    """Return the first cells of the line that add up to the total, if any do."""
    positions, has_one_sign = line
    wanted, reached, size = numbers[total], 0.0, 0.0
    parts = []
    for position in positions:
        if position in subtotals:
            continue
        parts.append(position)
        reached += numbers[position]
        size += abs(numbers[position])
        error = size * _FLOAT_ERROR
        # One part says nothing: two figures can be equal. A zero is a part too.
        if len(parts) > 1 and abs(reached - wanted) <= error:
            return tuple(parts)
        if has_one_sign:
            if size > abs(wanted) + error:
                break
        elif len(parts) == max_with_signs:
            break
    return ()
