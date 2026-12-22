"""Rules that every reader follows, so all formats give the same result."""

import re
from collections import defaultdict
from collections.abc import Callable
from functools import cache

from xltidy.book import BookWarning, CellType, Range, Sheet

# In points. The smallest readable text needs about 5.
_MIN_READABLE_HEIGHT = 5
# Parts of a number format that are not digits: "text", \x, _x, *x and [Red].
_LITERAL = re.compile(r'"[^"]*"|\\.|_.|\*.|\[[^\]]*\]')
# Each comma after the last digit divides the number by 1000.
_SCALING_COMMAS = re.compile(r"[0#?](,+)(?![0#?,])")


def simplify_number(number: int | float) -> int | float:
    """Return 1 instead of 1.0, because each format stores whole numbers its way."""
    is_whole = isinstance(number, float) and number.is_integer()
    return int(number) if is_whole and abs(number) < 2**53 else number


def impossible_dates_warnings(sheet: Sheet, cells: list[str]) -> list[BookWarning]:
    return cell_warnings(
        sheet,
        cells,
        "These cells have a date format but are not possible dates. "
        "They are read as numbers.",
    )


def cell_warnings(sheet: Sheet, cells: list[str], message: str) -> list[BookWarning]:
    """Return one warning about these cells, or none if there are no cells."""
    return [BookWarning(message, sheet.name, tuple(cells))] if cells else []


@cache
def find_divisor(number_format: str) -> int:
    """Return the number Excel divides by before showing a value, usually 1."""
    # The first section is for positive numbers.
    digits = _LITERAL.sub("", number_format).split(";")[0]
    commas = _SCALING_COMMAS.search(digits)
    return 1000 ** len(commas[1]) if commas else 1


@cache
def is_percent_format(number_format: str) -> bool:
    """Tell whether Excel multiplies the number by 100 before showing it."""
    return "%" in _LITERAL.sub("", number_format).split(";")[0]


def scaled_numbers_warnings(sheet: Sheet) -> list[BookWarning]:
    """Warn about numbers that are not what a person sees in Excel."""
    scaled = defaultdict(list)
    for cell in sheet.cells.values():
        if cell.type is CellType.NUMBER:
            divisor = find_divisor(cell.number_format)
            if divisor > 1:
                scaled[divisor].append(cell.coordinate)
    return [
        BookWarning(
            f"Excel shows these numbers divided by {divisor:,}. The values here are "
            'not divided, so a unit such as "thousands" in the title does not apply '
            "to them.",
            sheet.name,
            tuple(coordinates),
        )
        for divisor, coordinates in sorted(scaled.items())
    ]


HIDDEN_WARNING = "This content is in hidden rows or columns."


def add_layout(
    sheet: Sheet,
    *,
    merged: list[Range],
    is_row_hidden: Callable[[int], bool],
    is_column_hidden: Callable[[int], bool],
    row_heights: dict[int, float],
) -> list[BookWarning]:
    """Add merged ranges and hidden rows and columns to a sheet with its cells.

    Return warnings about content that a person would not see in Excel.
    """
    sheet.merged = sorted(merged)
    used = sheet.used_range
    if used is None:
        return []
    rows = range(used.first_row, used.last_row + 1)
    columns = range(used.first_column, used.last_column + 1)
    sheet.hidden_rows = {row for row in rows if is_row_hidden(row)}
    sheet.hidden_columns = {column for column in columns if is_column_hidden(column)}
    # The range can go on after the used range, so ask about each row and column.
    sheet.shown_by_merge = {
        (block.first_row, block.first_column)
        for block in sheet.merged
        if not all(map(is_row_hidden, range(block.first_row, block.last_row + 1)))
        and not all(
            map(is_column_hidden, range(block.first_column, block.last_column + 1))
        )
    }

    hidden, tiny, invisible = [], [], []
    for (row, _), cell in sheet.cells.items():
        if sheet.is_hidden(cell):
            hidden.append(cell.coordinate)
        elif row_heights.get(row, _MIN_READABLE_HEIGHT) < _MIN_READABLE_HEIGHT:
            tiny.append(cell.coordinate)
        elif cell.is_invisible and str(cell.value).strip():
            invisible.append(cell.coordinate)
    return [
        *cell_warnings(sheet, hidden, HIDDEN_WARNING),
        *cell_warnings(sheet, tiny, "This content is in rows too short to read."),
        *cell_warnings(
            sheet,
            invisible,
            "This content has the color of its background, so Excel may not show it.",
        ),
        *cell_warnings(
            sheet,
            _find_covered(sheet),
            "This content is covered by a merged range, so Excel does not show it.",
        ),
    ]


def _find_covered(sheet: Sheet) -> list[str]:
    """Return the cells with content under a merged range, except the first."""
    covered = []
    for block in sheet.merged:
        height = block.last_row - block.first_row + 1
        width = block.last_column - block.first_column + 1
        if height * width < len(sheet.cells):
            positions = (
                (row, column)
                for row in range(block.first_row, block.last_row + 1)
                for column in range(block.first_column, block.last_column + 1)
            )
        else:
            # A range can cover whole columns, with millions of empty cells.
            positions = (position for position in sheet.cells if position in block)
        for position in positions:
            is_first = position == (block.first_row, block.first_column)
            if position in sheet.cells and not is_first:
                covered.append(sheet.cells[position].coordinate)
    return covered
