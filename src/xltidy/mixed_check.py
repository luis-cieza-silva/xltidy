"""Find totals that are in a table as if they were one more item.

A region in the column of the cities, or a row without a city, has the sum of its
cities. Each figure is right, but whoever adds up the column counts them twice.
"""

import math
from collections import Counter, defaultdict
from collections.abc import Iterable, Iterator
from dataclasses import dataclass, field

from openpyxl.utils import get_column_letter

from xltidy._conversions import is_blank
from xltidy._sums import find_sums_of
from xltidy.book import CellValue
from xltidy.coverage_check import Position, group_by_sheet
from xltidy.report import Report, quote
from xltidy.result import Result, Table, Value

_MIXED = (
    "These rows are the sum of other rows of their table, so adding up the column "
    "counts them twice. Take them out of the table, and declare them with Total."
)
_DECLARED = (
    "The recipe declares these totals, and they are also rows of the table. Adding up "
    "the column counts them twice. Take them out, unless they are data too."
)

# With them, a sum is by chance in less than one of 1,000 tables.
_MIN_DIGITS = 3
# Smaller differences come from the decimals that a file loses.
_ERROR = 1e-9
_MAX_SHOWN = 3
# Every figure can be a total here, and not only the ones that no table has.
_MAX_PARTS_WITH_SIGNS = 100

Place = tuple[str, Position]
# A figure of a table: its column and the number of its row.
Figure = tuple[str, int]


@dataclass(slots=True)
class _Label:
    """What is known of the figures with a label, such as those of a region."""

    # How many figures could be a sum, and the ones that are, with their parts.
    count: int = 0
    sums: dict[Figure, list[Figure]] = field(default_factory=dict)
    # The numbers of each sum, by the labels of its parts. Equal figures in every month
    # say the same as one, so they count once.
    numbers: dict[frozenset[CellValue], set[tuple[float, ...]]] = field(
        default_factory=lambda: defaultdict(set)
    )

    def is_by_chance(self, others: int) -> bool:
        """Tell whether a table without totals could have these sums.

        The more digits the numbers have, the harder it is. The more labels, parts and
        figures without a sum there are, the easier it is to find one.
        """
        if len(self.sums) * 2 < self.count:
            return True
        digits = 0.0
        for parts, numbers in self.numbers.items():
            # A sum can be in four directions, with any number of parts.
            tried = math.log10(4 * len(parts))
            digits += max(0, sum(map(_count_digits, numbers)) - tried)
        tried = others * math.comb(self.count, len(self.sums))
        return digits < _MIN_DIGITS + math.log10(tried)


def check_mixed_totals(result: Result) -> Report:
    """Warn about the rows that are a total.

    If the recipe declares them, it can be on purpose: a table of indicators can have
    the exports, the imports and the balance.
    """
    report = Report()
    declared = {
        (name, position)
        for name, positions in group_by_sheet(t.total for t in result.totals).items()
        for position in positions
    }
    for table in result.tables:
        places = _find_figures(table)
        columns = {column for column, _ in places}
        labels = {
            name: [_read_label(row[name]) for row in table.rows]
            for name in table.columns
            if name not in columns
        }
        numbers = {(c, row): float(table.rows[row][c].value) for c, row in places}
        for name, content, label in _find_totals(places, numbers, labels, declared):
            text = _describe(content, label, labels[name], places)
            known = sum(places[figure] in declared for figure in label.sums)
            is_declared = known * 2 >= len(label.sums)
            report.warn(
                _DECLARED if is_declared else _MIXED,
                f"Table {quote(table.name)}, column {quote(name)}: {text}",
                weight=len(label.sums),
                is_doubtful=not is_declared,
            )
    return report


def _find_figures(table: Table) -> dict[Figure, Place]:
    """Return the cell of each figure of the table.

    Most cells of a column of figures are in one row. A label, such as a year, is in
    many.
    """
    figures = {}
    for name in table.columns:
        filled, places = 0, {}
        for number, row in enumerate(table.rows):
            value = row[name]
            filled += not is_blank(value.value)
            if isinstance(value.value, int | float) and (place := _locate(value)):
                places[name, number] = place
        is_repeated = len(set(places.values())) * 2 <= len(places)
        if len(places) * 2 > filled and not is_repeated:
            figures |= places
    return figures


def _read_label(value: Value) -> CellValue:
    return None if is_blank(value.value) else value.value


def _locate(value: Value) -> Place | None:
    """Return the cell of a value, if it comes only from one."""
    if isinstance(value.value, bool) or len(value.origins) != 1:
        return None
    for name, positions in group_by_sheet(value.origins).items():
        return name, next(iter(positions))
    return None


def _count_similar(name: str, labels: dict[str, list[CellValue]]) -> list[int]:
    """Count the rows that only differ from each one in that label, and itself."""
    others = [contents for other, contents in labels.items() if other != name]
    keys = list(zip(*others, strict=True)) if others else [()] * len(labels[name])
    counts = Counter(keys)
    return [counts[key] for key in keys]


def _find_totals(
    places: dict[Figure, Place],
    numbers: dict[Figure, float],
    labels: dict[str, list[CellValue]],
    declared: set[Place],
) -> Iterator[tuple[str, CellValue, _Label]]:
    """Return the labels whose figures are the sum of others, and not by chance."""
    found: dict[tuple[str, CellValue], _Label] = defaultdict(_Label)
    neutral = set()
    for total, parts in _find_sums(places, numbers, declared):
        used = [part for part in parts if numbers[part]]
        rows = [row for _, row in parts]
        if len(used) == 1:
            # The same figure in two rows does not say which one is the total.
            neutral.add(total)
        elif name := _find_name(total[1], rows, labels):
            label = found[name, labels[name][total[1]]]
            label.sums[total] = parts
            names = frozenset(labels[name][row] for _, row in used)
            label.numbers[names].add((numbers[total], *(numbers[p] for p in used)))

    similar = {name: _count_similar(name, labels) for name, _ in found}
    for (name, content), label in found.items():
        label.count = sum(
            labels[name][figure[1]] == content
            and (similar[name][figure[1]] > 2 or figure in label.sums)
            and number != 0
            and figure not in neutral
            for figure, number in numbers.items()
        )
        if not label.is_by_chance(len(set(labels[name]))):
            yield name, content, label


def _find_sums(
    places: dict[Figure, Place], numbers: dict[Figure, float], declared: set[Place]
) -> Iterator[tuple[Figure, list[Figure]]]:
    """Return the figures that are the sum of the ones next to them in the file.

    Other figures of the column between them mean that they are different things, such
    as two indicators, each one with its own regions.
    """
    groups: dict[tuple[str, str], dict[Position, Figure]] = defaultdict(dict)
    for figure, (sheet, position) in places.items():
        groups[figure[0], sheet][position] = figure
    for (_, sheet), figures in groups.items():
        totals = {position for position in figures if (sheet, position) in declared}
        contents = {position: numbers[figure] for position, figure in figures.items()}
        sums = find_sums_of(
            contents, set(figures), totals, max_with_signs=_MAX_PARTS_WITH_SIGNS
        )
        for position, parts in sums.items():
            yield figures[position], [figures[part] for part in parts]


def _find_name(
    total: int, parts: list[int], labels: dict[str, list[CellValue]]
) -> str | None:
    """Return the label that makes a total different from all its parts.

    What the parts have in common, such as the year, must be the same in the total.
    """
    found = None
    for name, contents in labels.items():
        values = {contents[part] for part in parts}
        is_other = contents[total] not in values
        if len(values) == 1 and is_other:
            return None
        if len(values) > 1 and is_other and None not in values:
            found = found or name
    return found


def _count_digits(numbers: Iterable[float]) -> float:
    """Count the digits that must be equal in a total and the sum of its parts.

    They are fewer if all the numbers are multiples of another one: the prices of two
    trains and of one have many digits, but only say that 2 is 1 + 1.
    """
    numbers = [abs(number) for number in numbers]
    step, largest = 0.0, max(numbers)
    for number in numbers:
        # The greatest common divisor, also for decimals.
        while number > largest * _ERROR:
            step, number = number, step % number
    return math.log10(largest / step)


def _describe(
    content: CellValue,
    label: _Label,
    contents: list[CellValue],
    places: dict[Figure, Place],
) -> str:
    # The one with more parts says more: a store can have no sales in a month.
    longest = max(map(len, label.sums.values()))
    total = min(
        (f for f in label.sums if len(label.sums[f]) == longest), key=places.get
    )
    parts = [quote(contents[row]) for _, row in label.sums[total]]
    if len(parts) > _MAX_SHOWN:
        parts[_MAX_SHOWN:] = [f"{len(parts) - _MAX_SHOWN:,} more"]
    sheet, (row, column) = places[total]
    cell = quote(f"{sheet}!{get_column_letter(column)}{row}")
    subject = "if it is empty, the figure" if content is None else quote(content)
    return (
        f"{subject} is the sum of {', '.join(parts[:-1])} and {parts[-1]}, in "
        f"{len(label.sums):,} of its {label.count:,} figures, such as {cell}"
    )
