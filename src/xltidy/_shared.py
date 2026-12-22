"""Rules that every reader follows, so all formats give the same result."""

from collections.abc import Callable

from xltidy.book import Range, Sheet

_MAX_EXAMPLES = 5
# In points. The smallest readable text needs about 5.
_MIN_READABLE_HEIGHT = 5


def simplify_number(number: int | float) -> int | float:
    """Return 1 instead of 1.0, because each format stores whole numbers its way."""
    is_whole = isinstance(number, float) and number.is_integer()
    return int(number) if is_whole and abs(number) < 2**53 else number


def list_examples(coordinates: list[str]) -> str:
    shown = ", ".join(coordinates[:_MAX_EXAMPLES])
    return f"{shown}, ..." if len(coordinates) > _MAX_EXAMPLES else shown


def impossible_dates_warning(sheet_name: str, coordinates: list[str]) -> str:
    return (
        f"Sheet {sheet_name!r}: {len(coordinates)} cells have a date format but "
        f"are not possible dates ({list_examples(coordinates)}). "
        "They are read as numbers."
    )


def add_layout(
    sheet: Sheet,
    *,
    merged: list[Range],
    is_row_hidden: Callable[[int], bool],
    is_column_hidden: Callable[[int], bool],
    row_heights: dict[int, float],
) -> list[str]:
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

    hidden, tiny = [], []
    for (row, column), cell in sheet.cells.items():
        if row in sheet.hidden_rows or column in sheet.hidden_columns:
            hidden.append(cell.coordinate)
        elif row_heights.get(row, _MIN_READABLE_HEIGHT) < _MIN_READABLE_HEIGHT:
            tiny.append(cell.coordinate)
    covered = _find_covered(sheet)

    messages = []
    if hidden:
        messages.append(
            f"Sheet {sheet.name!r}: {len(hidden)} of {len(sheet.cells)} cells with "
            f"content are in hidden rows or columns ({list_examples(hidden)})."
        )
    if tiny:
        messages.append(
            f"Sheet {sheet.name!r}: {len(tiny)} cells are in rows too short to read "
            f"({list_examples(tiny)})."
        )
    if covered:
        messages.append(
            f"Sheet {sheet.name!r}: {len(covered)} cells have content covered by a "
            f"merged range ({list_examples(covered)})."
        )
    return messages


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
