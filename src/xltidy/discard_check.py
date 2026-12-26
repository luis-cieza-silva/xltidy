"""Find data that the recipe discards instead of putting it in a table.

Discarding a cell needs only a reason, and any text is a reason. So a recipe could pass
the other checks by discarding the whole file. This looks at how many figures of each
sheet end up in the tables, and not at what the reason says.
"""

import re
from collections import Counter
from collections.abc import Collection
from dataclasses import dataclass, field

from xltidy._conversions import is_blank
from xltidy.book import Book, Cell, Range, Sheet, Visibility
from xltidy.coverage_check import Position, find_inside, group_by_sheet, is_number
from xltidy.fillers import FillerNumbers
from xltidy.report import Report, quote
from xltidy.result import Result

_EMPTY = "The tables have no content of the file. Put its data in them."
_NO_FIGURES = (
    "The tables have no figures, and the recipe discards the ones of the file. "
    "Put them in a table."
)
_MOST_DISCARDED = (
    "The recipe discards most of the figures of this sheet. "
    "If they are data, put them in a table."
)

_YEAR = re.compile(r"(19|20)[0-9]{2}(\.0)?")

# The numbers of the pages of an index, or a list of codes, are in only one column.
_MIN_COLUMNS = 2
_MIN_IN_COLUMN = 2
_MAX_REASONS = 3


@dataclass(slots=True)
class DiscardedData:
    report: Report = field(default_factory=Report)
    # The discarded figures that may be data.
    suspicious: set[tuple[str, Position]] = field(default_factory=set)


def check_discarded_data(
    book: Book, result: Result, totals: Collection[tuple[str, Position]] = ()
) -> DiscardedData:
    """Compare the discarded figures of each sheet with the ones in the tables.

    `totals` are the cells that another check added up: they are not lost.
    """
    found = DiscardedData()
    used_by_sheet = group_by_sheet(
        origin
        for table in result.tables
        for row in table.rows
        for value in row.values()
        for origin in value.origins
    )
    known = {(s, p) for s, places in _declared(result).items() for p in places}
    known |= set(totals)
    fillers = FillerNumbers(book)

    has_content = has_figures = uses_content = False
    problems = []
    for sheet in book.sheets:
        content = {p for p, cell in sheet.cells.items() if not is_blank(cell.value)}
        used = used_by_sheet.get(sheet.name, set()) & content
        has_content |= bool(content)
        uses_content |= bool(used)
        in_tables = sum(_is_amount(sheet.cells[p]) for p in used)
        has_figures |= in_tables > 0

        reasons = _find_reasons(sheet, result, content - used)
        discarded = {
            position
            for position in reasons
            if (sheet.name, position) not in known
            and _is_figure(sheet, sheet.cells[position], fillers)
        }
        if len(discarded) > in_tables and (columns := _count_columns(discarded)):
            given = Counter(reasons[position] for position in discarded)
            problems.append((sheet.name, in_tables, discarded, given, columns))

    for name, in_tables, discarded, given, columns in problems:
        is_table = columns >= _MIN_COLUMNS
        if has_figures and not is_table:
            continue
        found.suspicious |= {(name, position) for position in discarded}
        count = len(discarded)
        shown = ", ".join(quote(r) for r, _ in given.most_common(_MAX_REASONS))
        more = ", ..." if len(given) > _MAX_REASONS else ""
        text = (
            f"{quote(name)}: {count:,} discarded as {shown}{more}, and "
            f"{in_tables:,} in the tables"
        )
        if has_figures:
            found.report.warn(_MOST_DISCARDED, text, weight=count, is_doubtful=True)
        elif is_table:
            found.report.fail(_NO_FIGURES, text, weight=count)
        else:
            # It can be a file with only an index, so there would be nothing to correct.
            found.report.warn(_NO_FIGURES, text, weight=count, is_doubtful=True)
    if has_content and not uses_content:
        found.report.fail(_EMPTY)
    return found


def _declared(result: Result) -> dict[str, set[Position]]:
    return group_by_sheet(total.total for total in result.totals)


def _find_reasons(
    sheet: Sheet, result: Result, left: set[Position]
) -> dict[Position, str]:
    """Return the first reason that the recipe gives for each discarded cell."""
    reasons: dict[Position, str] = {}
    for discard in result.discarded:
        if discard.sheet == sheet.name:
            for position in find_inside(Range.parse(discard.cells), left):
                reasons.setdefault(position, discard.reason)
    return reasons


def _is_figure(sheet: Sheet, cell: Cell, fillers: FillerNumbers) -> bool:
    """Tell whether it is a number that people see, and that says something.

    Hidden cells have their own check. A zero is what an unused template has.
    """
    return (
        _is_amount(cell)
        and cell.value != 0
        and cell.value not in fillers
        and sheet.visibility is Visibility.VISIBLE
        and not sheet.is_hidden(cell)
    )


def _is_amount(cell: Cell) -> bool:
    """Tell whether it is a number that is not a year, such as the ones of a header."""
    return is_number(cell) and not _YEAR.fullmatch(str(cell.value).strip())


def _count_columns(positions: set[Position]) -> int:
    """Count the columns with more than one of these numbers."""
    columns = Counter(column for _, column in positions)
    return sum(n >= _MIN_IN_COLUMN for n in columns.values())
