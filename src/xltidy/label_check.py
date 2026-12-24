"""Find labels that are not in the tables, or that are probably not labels.

The other checks compare each value with its cell. They cannot see a label that is only
in the name of a column, because nothing says which cell it came from.
"""

from collections.abc import Iterator

from xltidy._dates import is_period
from xltidy.book import Book, CellType, CellValue, Range, Sheet
from xltidy.coverage_check import Position
from xltidy.report import Report, quote
from xltidy.result import FILE_ORIGIN, SHEET_ORIGIN, Result, Table, Value

_PERIODS = (
    "These columns are periods, such as one for each month, and the recipe discards "
    "their headers. Nothing compares the name of a column with the file. Use one row "
    "for each period, with a column that cites its header."
)
_MAX_COLUMNS = 4

Place = tuple[str, Position]


def check_labels(book: Book, result: Result) -> Report:
    report = Report()
    sheets = {sheet.name: sheet for sheet in book.sheets}
    used = {
        place
        for table in result.tables
        for row in table.rows
        for value in row.values()
        for place in _find_places(value)
    }
    for table in result.tables:
        _check_periods(table, sheets, used, report)
    return report


def _check_periods(
    table: Table, sheets: dict[str, Sheet], used: set[Place], report: Report
) -> None:
    headers = {}
    for name in table.columns:
        header = _find_header(table, name, sheets)
        if header and header not in used:
            headers[name] = header
    contents = {
        name: sheets[sheet].cells[position].value
        for name, (sheet, position) in headers.items()
    }
    if len(set(contents.values())) < 2:
        return
    shown = [
        f"{quote(name)} is {quote(content)}"
        for name, content in list(contents.items())[:_MAX_COLUMNS]
    ]
    if len(contents) > _MAX_COLUMNS:
        shown.append(f"{len(contents) - _MAX_COLUMNS:,} more")
    text = f"Table {quote(table.name)}: {', '.join(shown)}"
    report.warn(_PERIODS, text, is_doubtful=True)


def _find_header(table: Table, name: str, sheets: dict[str, Sheet]) -> Place | None:
    """Return the period over the figures of a column, if all are in one of the file."""
    # The first figure of each column of the file.
    first: dict[tuple[str, int], int] = {}
    for row in table.rows:
        places = list(_find_places(row[name]))
        if len(places) != 1 or places[0][0] not in sheets:
            continue
        [(sheet, (number, column))] = places
        cell = sheets[sheet].cells.get((number, column))
        if cell and cell.type is CellType.NUMBER:
            first[sheet, column] = min(number, first.get((sheet, column), number))
    if len({sheet for sheet, _ in first}) != len(first):
        return None
    for (sheet, column), number in first.items():
        for above in range(number - 1, 0, -1):
            content: CellValue = None
            if cell := sheets[sheet].cells.get((above, column)):
                content = cell.value
            if is_period(content):
                return sheet, (above, column)
            if isinstance(content, str) and content.strip():
                break
    return None


def _find_places(value: Value) -> Iterator[Place]:
    for origin in value.origins:
        if not origin.startswith((SHEET_ORIGIN, FILE_ORIGIN)):
            sheet, _, coordinate = origin.rpartition("!")
            cell = Range.parse(coordinate)
            yield sheet, (cell.first_row, cell.first_column)
