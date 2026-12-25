"""Find content of the file that the recipe left out without saying so.

Every cell with content must be in a table or discarded with a reason. This runs
outside the recipe, which cannot be trusted to say what it missed. It does not judge
whether a reason is right: the report shows the reasons so a person can.
"""

import re
from collections import Counter
from collections.abc import Collection, Iterable, Iterator
from dataclasses import dataclass
from itertools import groupby

from xltidy._conversions import is_blank
from xltidy._shared import is_invisible
from xltidy.book import Book, Cell, CellType, Range, Sheet, Visibility
from xltidy.hidden import HiddenBlock, find_hidden, group_hidden
from xltidy.report import Report, quote
from xltidy.result import FILE_ORIGIN, SHEET_ORIGIN, Discard, Result

CHECK_NAME = "No content was left out"

_LEFT_OUT = "This content is not in the tables, and the recipe does not discard it."
_HIDDEN_LEFT_OUT = (
    "This hidden content is not in the tables, and the recipe does not discard it. "
    "Include it if it continues the visible table, or discard it with a reason. "
    "To read it, the recipe must use book.with_hidden()."
)
_BOTH = "This content is in a table, and the recipe also discards it."
_NO_SHEET = "The recipe discards something in a sheet that is not in the file."

_NOTHING = "The recipe discards cells that have no content."
NUMBERS_WARNING = "The recipe discards numbers. Check the reason."
_HIDDEN_DISCARDED = (
    "The recipe discards hidden numbers that are similar to the visible table next to "
    "them. They may be other periods of the same table. If they are, include them."
)
_HIDDEN_USED = "The tables have content that Excel hides. A column marks its rows."

_INVISIBLE_USED = (
    "The tables have content that Excel may not show, because of its color or its "
    "number format. Check that it is not a leftover."
)

_NUMBER_AS_TEXT = re.compile(r"[(−-]?\s*\d[\d.,'\s]*%?\)?")
_MAX_SHEETS = 30
_MAX_REASONS = 10

Position = tuple[int, int]


@dataclass(slots=True)
class SheetCoverage:
    """How many cells with content a sheet has, and where they ended up."""

    name: str
    used: int
    discarded: int
    left_out: int
    # How many of all of them are hidden.
    hidden: int

    @property
    def total(self) -> int:
        return self.used + self.discarded + self.left_out


@dataclass(slots=True)
class Coverage:
    report: Report
    sheets: list[SheetCoverage]
    # How many cells were discarded for each reason.
    reasons: Counter[str]
    # Discarded numbers that may be data.
    suspicious: set[tuple[str, Position]]

    def render(self) -> str:
        """Return the counts as text. The report has its own."""
        lines = []
        # The sheets with a problem go first if they do not all fit.
        shown = self.sheets
        if len(shown) > _MAX_SHEETS:
            shown = sorted(shown, key=lambda s: s.left_out == 0)[:_MAX_SHEETS]
        for sheet in shown:
            lines.append(
                f"  Sheet {quote(sheet.name)}: {_count_cells(sheet.total)}. "
                f"In tables: {sheet.used:,}. Discarded: {sheet.discarded:,}. "
                f"Left out: {sheet.left_out:,}."
                + (f" Hidden in Excel: {sheet.hidden:,}." if sheet.hidden else "")
            )
        if len(self.sheets) > len(shown):
            lines.append(f"  ... {len(self.sheets) - len(shown):,} more sheets")
        for reason, count in self.reasons.most_common(_MAX_REASONS):
            lines.append(f"  Discarded as {quote(reason)}: {_count_cells(count)}")
        if len(self.reasons) > _MAX_REASONS:
            lines.append(f"  ... {len(self.reasons) - _MAX_REASONS:,} more reasons")
        return "\n".join(lines)


def check_coverage(book: Book, result: Result) -> Coverage:
    report = Report()
    used = group_by_sheet(
        origin
        for table in result.tables
        for row in table.rows
        for value in row.values()
        for origin in value.origins
    )
    totals = group_by_sheet(total.total for total in result.totals)
    names = {sheet.name for sheet in book.sheets}
    # Repeated discards say nothing new.
    discards: dict[str, dict[Discard, None]] = {name: {} for name in names}
    for discard in result.discarded:
        if discard.sheet in names:
            discards[discard.sheet][discard] = None
        else:
            report.fail(_NO_SHEET, f"{quote(discard.sheet)}, {discard.cells}")

    sheets, reasons, suspicious = [], Counter(), set()
    for sheet in book.sheets:
        coverage = _check_sheet(
            sheet,
            used.get(sheet.name, set()),
            totals.get(sheet.name, set()),
            list(discards[sheet.name]),
            reasons,
            suspicious,
            report,
        )
        if coverage.total:
            sheets.append(coverage)
    outcome = f"Passed: {_count_cells(sum(sheet.total for sheet in sheets))}"
    report.checks[CHECK_NAME] = outcome if report.passed else "Failed"
    return Coverage(report, sheets, reasons, suspicious)


def _check_sheet(
    sheet: Sheet,
    used: set[Position],
    totals: set[Position],
    discards: list[Discard],
    reasons: Counter[str],
    suspicious: set[tuple[str, Position]],
    report: Report,
) -> SheetCoverage:
    # A cell with only spaces looks empty, so nobody has to explain it. A formula
    # without a saved result has no value here, but it does in Excel.
    content = {
        position
        for position, cell in sheet.cells.items()
        if not is_blank(cell.value) or cell.type is CellType.NOT_CALCULATED
    }
    is_hidden_sheet = sheet.visibility is not Visibility.VISIBLE
    hidden = {
        position
        for position in content
        if is_hidden_sheet or sheet.is_hidden(sheet.cells[position])
    }
    used = used & content

    discarded: set[Position] = set()
    reason_of: dict[Position, str] = {}
    for discard in discards:
        found = find_inside(Range.parse(discard.cells), content)
        if not found:
            report.warn(_NOTHING, f"{quote(sheet.name)}, {discard.cells}")
        if new := found - discarded - used:
            reasons[discard.reason] += len(new)
            reason_of |= dict.fromkeys(new, discard.reason)
        discarded |= found

    def tell(add, message: str, positions: set[Position]) -> None:
        for block in group_ranges(positions, content):
            add(message, _describe(sheet, block))

    left_out = content - used - discarded
    numbers = {p for p in discarded - used - totals if is_number(sheet.cells[p])}
    tell(report.fail, _LEFT_OUT, left_out - hidden)
    for hidden_block in find_hidden(sheet, left_out & hidden):
        report.fail(_HIDDEN_LEFT_OUT, f"{quote(sheet.name)}, {hidden_block.describe()}")
    for block, positions in _find_discarded_tables(sheet, numbers & hidden, used):
        given = sorted({reason_of[position] for position in positions})
        report.warn(
            _HIDDEN_DISCARDED,
            f"{quote(sheet.name)}, {block.describe()}, discarded as "
            + ", ".join(quote(reason) for reason in given[:3])
            + (", ..." if len(given) > 3 else ""),
            is_doubtful=True,
        )
        suspicious |= {(sheet.name, position) for position in positions}
        # They already have a warning.
        numbers -= positions
    tell(report.fail, _BOTH, used & discarded)
    tell(report.warn, NUMBERS_WARNING, numbers)
    if shown := used & hidden:
        report.warn(_HIDDEN_USED, f"{quote(sheet.name)}: {_count_cells(len(shown))}")

    invisible = {p for p in used - hidden if is_invisible(sheet.cells[p])}
    tell(report.warn, _INVISIBLE_USED, invisible)

    return SheetCoverage(
        sheet.name,
        used=len(used),
        discarded=len(discarded - used),
        left_out=len(left_out),
        hidden=len(hidden),
    )


def _find_discarded_tables(
    sheet: Sheet, numbers: set[Position], used: set[Position]
) -> list[tuple[HiddenBlock, set[Position]]]:
    """Return the hidden numbers that no table uses, next to similar ones that are."""

    def get_line(position: Position) -> tuple[str, int]:
        row, column = position
        if column in sheet.hidden_columns:
            return "column", column
        return "row", row

    # A line with some numbers in a table is not left out: the others are subtotals.
    in_tables = {get_line(p) for p in used if is_number(sheet.cells[p])}
    left = [position for position in numbers if get_line(position) not in in_tables]
    return [
        (block, positions)
        for block, positions in group_hidden(sheet, left, used)
        # Only zeros is what an unused column of a template has.
        if block.looks_like_table and any(sheet.cells[p].value != 0 for p in positions)
    ]


def _count_cells(count: int) -> str:
    return "1 cell" if count == 1 else f"{count:,} cells"


def is_number(cell: Cell) -> bool:
    if isinstance(cell.value, str):
        return bool(_NUMBER_AS_TEXT.fullmatch(cell.value.strip()))
    return cell.type is CellType.NUMBER


def group_by_sheet(origins: Iterable[str]) -> dict[str, set[Position]]:
    """Return the cells of each sheet, without the names of sheets and files."""
    grouped: dict[str, set[Position]] = {}
    for origin in set(origins):
        if not origin.startswith((SHEET_ORIGIN, FILE_ORIGIN)):
            sheet, _, coordinate = origin.rpartition("!")
            cell = Range.parse(coordinate)
            grouped.setdefault(sheet, set()).add((cell.first_row, cell.first_column))
    return grouped


def find_inside(block: Range, content: Collection[Position]) -> set[Position]:
    height = block.last_row - block.first_row + 1
    width = block.last_column - block.first_column + 1
    if height * width > len(content):
        # A range can cover whole columns, with millions of empty cells.
        return {position for position in content if position in block}
    return {
        (row, column)
        for row in range(block.first_row, block.last_row + 1)
        for column in range(block.first_column, block.last_column + 1)
        if (row, column) in content
    }


@dataclass(slots=True)
class _Block:
    """A range where every cell with content has the same problem."""

    range: Range
    first: Position
    count: int
    # Whether it has all the content of its rows.
    is_whole: bool

    def join(self, other: "_Block") -> bool:
        """Add the block of the next row, if the result has no other content."""
        mine, its = self.range, other.range
        same_columns = (mine.first_column, mine.last_column) == (
            its.first_column,
            its.last_column,
        )
        if not same_columns and not (self.is_whole and other.is_whole):
            return False
        self.range = Range(
            mine.first_row,
            min(mine.first_column, its.first_column),
            its.last_row,
            max(mine.last_column, its.last_column),
        )
        self.count += other.count
        self.is_whole = self.is_whole and other.is_whole
        return True


def group_ranges(positions: set[Position], content: set[Position]) -> Iterator[_Block]:
    """Group cells in ranges that a person can find, and a recipe can discard.

    Empty cells can be inside a range, so a table with gaps is still one range.
    """
    if not positions:
        return
    rows: dict[int, list[int]] = {}
    for row, column in sorted(content):
        rows.setdefault(row, []).append(column)

    last: _Block | None = None
    for row, columns in rows.items():
        blocks = _find_blocks(row, columns, positions)
        if last and len(blocks) == 1 and last.join(blocks[0]):
            continue
        if last:
            yield last
        yield from blocks[:-1]
        last = blocks[-1] if blocks else None
    if last:
        yield last


def _find_blocks(
    row: int, columns: list[int], positions: set[Position]
) -> list[_Block]:
    """Group the wanted cells of a row that have no other content between them."""
    blocks = []
    for is_wanted, group in groupby(columns, key=lambda c: (row, c) in positions):
        if is_wanted:
            run = list(group)
            place = Range(row, run[0], row, run[-1])
            is_whole = len(run) == len(columns)
            blocks.append(_Block(place, (row, run[0]), len(run), is_whole))
    return blocks


def _describe(sheet: Sheet, block: _Block) -> str:
    first = sheet.cells[block.first]
    what = "a formula without a result" if first.value is None else quote(first.value)
    if block.count == 1:
        return f"{quote(sheet.name)}, {first.coordinate}: {what}"
    return (
        f"{quote(sheet.name)}, {block.range}: {block.count:,} cells, "
        f"the first is {what}"
    )
