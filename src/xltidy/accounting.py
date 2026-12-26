"""Say where each number of the file ended up, so that the counts add up.

It only counts numbers: with the titles and the notes together, a person cannot tell if
a figure is missing.
"""

from collections.abc import Collection
from dataclasses import dataclass, field

from xltidy._conversions import is_blank
from xltidy.book import Book, Range
from xltidy.coverage_check import (
    Position,
    find_inside,
    group_by_sheet,
    group_ranges,
    is_number,
)
from xltidy.result import Result

Place = tuple[str, Position]


@dataclass(slots=True)
class Group:
    """Numbers that are not in the tables for the same reason."""

    numbers: int = 0
    # Such as "2023!B5:B12".
    ranges: list[str] = field(default_factory=list)
    # A check found that some of them may be data.
    is_suspicious: bool = False


@dataclass(slots=True)
class Accounting:
    """All the numbers of a file: in the tables, totals, discarded and left out."""

    in_tables: int = 0
    # Numbers that are not in the tables and add up other cells.
    totals: int = 0
    # The other discarded numbers, by the reason that the recipe gave.
    discarded: dict[str, Group] = field(default_factory=dict)
    # The recipe says nothing about them, so the check fails.
    left_out: Group = field(default_factory=Group)
    # Discarded cells without a number, by reason.
    texts: dict[str, int] = field(default_factory=dict)

    @property
    def discarded_numbers(self) -> int:
        return sum(group.numbers for group in self.discarded.values())

    @property
    def outside(self) -> int:
        return self.totals + self.discarded_numbers + self.left_out.numbers

    @property
    def numbers(self) -> int:
        return self.in_tables + self.outside


def count_numbers(
    book: Book,
    result: Result,
    totals: Collection[Place] = (),
    suspicious: Collection[Place] = (),
) -> Accounting:
    """Count the numbers of the file. `totals` are the ones that a check added up."""
    accounting = Accounting()
    used_by_sheet = group_by_sheet(
        origin
        for table in result.tables
        for row in table.rows
        for value in row.values()
        for origin in value.origins
    )
    for sheet in book.sheets:
        name = sheet.name
        content = {p for p, cell in sheet.cells.items() if not is_blank(cell.value)}
        numbers = {p for p in content if is_number(sheet.cells[p])}
        used = used_by_sheet.get(name, set())
        accounting.in_tables += len(numbers & used)

        left = content - used
        added_up = {p for p in numbers & left if (name, p) in totals}
        accounting.totals += len(added_up)

        # A recipe can discard a column cell by cell, so they are joined by reason.
        by_reason: dict[str, set[Position]] = {}
        for discard in result.discarded:
            if discard.sheet != name:
                continue
            found = find_inside(Range.parse(discard.cells), content) & left
            left -= found
            if texts := len(found - numbers):
                count = accounting.texts.get(discard.reason, 0)
                accounting.texts[discard.reason] = count + texts
            if others := (found & numbers) - added_up:
                by_reason.setdefault(discard.reason, set()).update(others)
        groups = [
            (accounting.discarded.setdefault(reason, Group()), positions)
            for reason, positions in by_reason.items()
        ]
        groups.append((accounting.left_out, (left & numbers) - added_up))
        for group, positions in groups:
            group.numbers += len(positions)
            group.is_suspicious |= any((name, p) in suspicious for p in positions)
            for block in group_ranges(positions, content):
                first, _, last = str(block.range).partition(":")
                cells = first if first == last else f"{first}:{last}"
                group.ranges.append(f"{name}!{cells}")
    return accounting
