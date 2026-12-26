"""Rules that every reader follows, so all formats give the same result."""

import re
from collections import defaultdict
from collections.abc import Callable
from functools import cache

from xltidy.book import BookWarning, Cell, CellType, Range, Sheet

# In points. The smallest readable text needs about 5.
_MIN_READABLE_HEIGHT = 5
# Parts of a number format that are not digits: "text", \x, _x, *x and [Red].
_LITERAL = re.compile(r'"[^"]*"|\\.|_.|\*.|\[[^\]]*\]')
_QUOTED = re.compile(r'"[^"]*"|\\.')
_CONDITION = re.compile(r"\[[<>=]")
_ELAPSED = re.compile(r"\[(h+|m+|s+)\]", re.IGNORECASE)
_CURRENCY = re.compile(r"\[\$[^-\]]")
# Each comma after the last digit divides the number by 1000.
_SCALING_COMMAS = re.compile(r"[0#?](,+)(?![0#?,])")
# "#" does not show a zero, and "?" leaves a space.
_OPTIONAL_DIGITS = "#?, "
# A subtraction that should be zero can leave a number such as 2.8e-17.
_ALMOST_ZERO = 1e-9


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


@cache
def find_hidden_kinds(number_format: str) -> frozenset[str]:
    """Return what a number format does not show: positive, negative, zero or text.

    A format has up to four sections, such as `0;-0;;@`, and an empty one shows
    nothing. A format with conditions, such as `[<5]`, is not understood, and then
    nothing is said about it.
    """
    if _CONDITION.search(_QUOTED.sub("", number_format)):
        return frozenset()
    sections = [part.strip() for part in _simplify_format(number_format).split(";")]
    positive = sections[0]
    negative = sections[1] if len(sections) > 1 else positive
    zero = sections[2] if len(sections) > 2 else positive
    text = sections[3] if len(sections) > 3 else "@"
    hidden = {
        kind
        for kind, section in [
            ("positive", positive),
            ("negative", negative),
            ("zero", zero),
            ("text", text),
        ]
        if not section
    }
    if not zero.strip(_OPTIONAL_DIGITS):
        hidden.add("zero")
    return frozenset(hidden)


@cache
def find_smallest_shown(number_format: str) -> tuple[float, float]:
    """Return the smallest positive and negative numbers that a format shows.

    `#,###` rounds 0.2 to zero, and then shows nothing, not even the sign of -0.2. The
    numbers have no sign, and are 0 if the format always shows something.
    """
    if _CONDITION.search(_QUOTED.sub("", number_format)):
        return 0, 0
    sections = _simplify_format(number_format).split(";")

    def find(section: str) -> float:
        section = section.strip()
        if not section or section.strip(_OPTIONAL_DIGITS):
            return 0
        commas = _SCALING_COMMAS.search(section)
        return 0.5 * 1000 ** (len(commas[1]) if commas else 0)

    return find(sections[0]), find(sections[1] if len(sections) > 1 else sections[0])


@cache
def has_text_for_zero(number_format: str) -> bool:
    """Tell whether a format has a section for zeros with a text, such as `0;-0;"-"`.

    Excel shows it even if the sheet hides its zeros.
    """
    if _CONDITION.search(_QUOTED.sub("", number_format)):
        return False
    sections = _simplify_format(number_format).split(";")
    zero = sections[2] if len(sections) > 2 else ""
    return bool(zero.strip(_OPTIONAL_DIGITS)) and "0" not in zero


def _simplify_format(number_format: str) -> str:
    """Leave in a number format only what can be seen, and the end of each section."""

    def replace(part: re.Match) -> str:
        found = part[0]
        if found[0] == '"':
            shown = found[1:-1]
        elif found[0] == "\\":
            shown = found[1]
        elif found[0] == "[":
            # An elapsed time such as [h], or a currency such as [$S/-280A]. The rest
            # are colors and languages.
            is_shown = _ELAPSED.fullmatch(found) or _CURRENCY.match(found)
            shown = "x" if is_shown else ""
        else:
            # "_x" leaves a space, and "*x" fills the cell without the value.
            shown = ""
        return "x" if shown.strip() else ""

    return _LITERAL.sub(replace, number_format)


def find_format_problem(cell: Cell) -> str | None:
    """Tell if its number format hides the cell, as "value" or "zero"."""
    if cell.type is CellType.TEXT:
        kind = "text"
    elif cell.type is CellType.DATE:
        kind = "positive"
    elif cell.type is CellType.NUMBER:
        kind = "zero" if cell.value == 0 else "positive"
        if cell.value < 0:
            kind = "negative"
    else:
        return None
    if kind in find_hidden_kinds(cell.number_format):
        return "zero" if kind == "zero" else "value"
    if cell.type is CellType.NUMBER and cell.value:
        positive, negative = find_smallest_shown(cell.number_format)
        if abs(cell.value) < (positive if cell.value > 0 else negative):
            return "zero" if abs(cell.value) < _ALMOST_ZERO else "value"
    return None


def is_invisible(cell: Cell) -> bool:
    """Tell whether Excel shows nothing, although the cell has some content.

    A zero that looks empty does not count: it is common, and has its own warning.
    """
    if isinstance(cell.value, str) and not cell.value.strip():
        return False
    return cell.has_background_color or find_format_problem(cell) == "value"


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
            "to them. Recipes should give these values, with their own unit.",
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
    hides_zeros: bool,
) -> list[BookWarning]:
    """Add merged ranges and hidden rows and columns to a sheet with its cells.

    Return warnings about content that a person would not see in Excel. A sheet has an
    option, `hides_zeros`, that shows all its zeros as empty cells.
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

    hidden, tiny, same_color, no_format, zeros = [], [], [], [], []
    for (row, _), cell in sheet.cells.items():
        if sheet.is_hidden(cell):
            hidden.append(cell.coordinate)
        elif row_heights.get(row, _MIN_READABLE_HEIGHT) < _MIN_READABLE_HEIGHT:
            tiny.append(cell.coordinate)
        elif is_invisible(cell):
            group = same_color if cell.has_background_color else no_format
            group.append(cell.coordinate)
        elif find_format_problem(cell) == "zero" or (
            hides_zeros
            and cell.type is CellType.NUMBER
            and cell.value == 0
            and not has_text_for_zero(cell.number_format)
        ):
            zeros.append(cell.coordinate)
    return [
        *cell_warnings(sheet, hidden, HIDDEN_WARNING),
        *cell_warnings(sheet, tiny, "This content is in rows too short to read."),
        *cell_warnings(
            sheet,
            same_color,
            "This content has the color of its background, so Excel may not show it.",
        ),
        *cell_warnings(
            sheet,
            no_format,
            "The number format of these cells hides their content, so they look empty.",
        ),
        *cell_warnings(
            sheet,
            zeros,
            "Excel shows these zeros as empty cells. Check that they are zeros and not "
            "missing data.",
        ),
        *cell_warnings(
            sheet,
            [sheet.cells[p].coordinate for p in find_covered(sheet)],
            "This content is covered by a merged range, so Excel does not show it.",
        ),
    ]


def find_covered(sheet: Sheet) -> list[tuple[int, int]]:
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
                covered.append(position)
    return covered
