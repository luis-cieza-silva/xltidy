"""Rules that every reader follows, so all formats give the same result."""

import re
from collections import defaultdict
from collections.abc import Callable
from functools import cache

from driftmend.book import (
    BookWarning,
    Cell,
    CellType,
    Range,
    Sheet,
    WarningKind,
)

_MIN_READABLE_HEIGHT = 5
LITERAL = re.compile(r'"[^"]*"|\\.|_.|\*.|\[[^\]]*\]')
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
    is_whole = isinstance(number, float) and number.is_integer()
    return int(number) if is_whole and abs(number) < 2**53 else number


def impossible_dates_warnings(sheet: Sheet, cells: list[str]) -> list[BookWarning]:
    return cell_warnings(
        sheet,
        cells,
        WarningKind.IMPOSSIBLE_DATE,
        "These cells have a date format but are not possible dates. "
        "They are read as numbers.",
    )


def cell_warnings(
    sheet: Sheet, cells: list[str], kind: WarningKind, message: str
) -> list[BookWarning]:
    return [BookWarning(message, sheet.name, tuple(cells), kind)] if cells else []


def undo_wrong_encoding(text: str) -> str:
    if text.isascii():
        return text
    try:
        return b"".join(map(_to_byte, text)).decode("utf-8")
    except UnicodeError:
        return text


def _to_byte(letter: str) -> bytes:
    # Windows-1252 is Latin-1 with more signs, and leaves five bytes without one.
    try:
        return letter.encode("cp1252")
    except UnicodeEncodeError:
        return letter.encode("latin-1")


@cache
def find_divisor(number_format: str) -> int:
    digits = LITERAL.sub("", number_format).split(";")[0]
    commas = _SCALING_COMMAS.search(digits)
    return 1000 ** len(commas[1]) if commas else 1


@cache
def _read_sections(number_format: str) -> list[str] | None:
    if _CONDITION.search(_QUOTED.sub("", number_format)):
        return None
    return [part.strip() for part in _simplify_format(number_format).split(";")]


def has_text_for_zero(number_format: str) -> bool:
    sections = _read_sections(number_format) or []
    zero = sections[2] if len(sections) > 2 else ""
    return bool(zero.strip(_OPTIONAL_DIGITS)) and "0" not in zero


def _simplify_format(number_format: str) -> str:
    def replace(part: re.Match) -> str:
        found = part[0]
        if found[0] == '"':
            shown = found[1:-1]
        elif found[0] == "\\":
            shown = found[1]
        elif found[0] == "[":
            is_shown = _ELAPSED.fullmatch(found) or _CURRENCY.match(found)
            shown = "x" if is_shown else ""
        else:
            shown = ""
        return "x" if shown.strip() else ""

    return LITERAL.sub(replace, number_format)


def find_format_problem(cell: Cell) -> str | None:
    sections = _read_sections(cell.number_format)
    if sections is None:
        return None
    is_number = cell.type is CellType.NUMBER
    if cell.type is CellType.TEXT:
        section = sections[3] if len(sections) > 3 else "@"
    elif is_number or cell.type is CellType.DATE:
        place = 0
        if is_number and cell.value <= 0:
            place = 1 if cell.value < 0 else 2
        section = sections[place] if place < len(sections) else sections[0]
    else:
        return None
    if section.strip(_OPTIONAL_DIGITS) or (section and not is_number):
        return None
    if is_number and cell.value == 0:
        return "zero"
    if section:
        # `#,###` rounds 0.2 to zero, and then shows nothing, not even its sign.
        commas = _SCALING_COMMAS.search(section)
        if abs(cell.value) >= 0.5 * 1000 ** (len(commas[1]) if commas else 0):
            return None
        return "zero" if abs(cell.value) < _ALMOST_ZERO else "value"
    return "value"


def is_invisible(cell: Cell) -> bool:
    if isinstance(cell.value, str) and not cell.value.strip():
        return False
    return cell.has_background_color or find_format_problem(cell) == "value"


def scaled_numbers_warnings(sheet: Sheet) -> list[BookWarning]:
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
            WarningKind.SCALED,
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
    sheet.merged = sorted(merged)
    used = sheet.used_range
    if used is None:
        return []
    rows = range(used.first_row, used.last_row + 1)
    columns = range(used.first_column, used.last_column + 1)
    sheet.hidden_rows = {row for row in rows if is_row_hidden(row)}
    sheet.hidden_columns = {column for column in columns if is_column_hidden(column)}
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
        *cell_warnings(sheet, hidden, WarningKind.HIDDEN, HIDDEN_WARNING),
        *cell_warnings(
            sheet,
            tiny,
            WarningKind.SHORT_ROW,
            "This content is in rows too short to read.",
        ),
        *cell_warnings(
            sheet,
            same_color,
            WarningKind.SAME_COLOR,
            "This content has the color of its background, so Excel may not show it.",
        ),
        *cell_warnings(
            sheet,
            no_format,
            WarningKind.NO_FORMAT,
            "The number format of these cells hides their content, so they look empty.",
        ),
        *cell_warnings(
            sheet,
            zeros,
            WarningKind.EMPTY_ZERO,
            "Excel shows these zeros as empty cells. Check that they are zeros and not "
            "missing data.",
        ),
        *cell_warnings(
            sheet,
            [sheet.cells[p].coordinate for p in find_covered(sheet)],
            WarningKind.COVERED,
            "This content is covered by a merged range, so Excel does not show it.",
        ),
    ]


def find_covered(sheet: Sheet) -> list[tuple[int, int]]:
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
            positions = (position for position in sheet.cells if position in block)
        for position in positions:
            is_first = position == (block.first_row, block.first_column)
            if position in sheet.cells and not is_first:
                covered.append(position)
    return covered
