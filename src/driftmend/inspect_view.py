"""Explain to a person what `inspect` found, in the words of somebody who uses Excel."""

import re
from collections.abc import Iterable, Iterator, Sequence
from dataclasses import dataclass, field
from datetime import datetime, time
from decimal import ROUND_HALF_UP, Decimal

from driftmend._shared import LITERAL, find_divisor
from driftmend.book import (
    Book,
    BookWarning,
    Cell,
    CellType,
    CellValue,
    Range,
    Sheet,
    Visibility,
    WarningKind,
)
from driftmend.hidden import find_hidden
from driftmend.inspection import describe_print_area, find_visible_rows
from driftmend.notes import Note, count, join_words
from driftmend.similar_sheets import find_similar

_MAX_PLACES = 3
_MAX_NAMES = 8
_MAX_TEXT = 40
_MAX_TITLE_ROW = 12
_UNIT = re.compile(r"\b(miles|millones|thousands?|millions?)\b", re.IGNORECASE)
_PLAIN_FORMAT = re.compile(r"[#0, ]+(?:\.(0+))?,+ *")

_MAX_DATA_ROWS = 5
_MAX_ROWS_ABOVE = 10
_MIN_NUMBERS_IN_ROW = 2
_YEARS = range(1900, 2101)


@dataclass(frozen=True, slots=True)
class SheetGroup:
    label: str
    sheets: list[Sheet] = field(default_factory=list)


@dataclass(frozen=True, slots=True)
class _Words:
    title: str
    why: str = ""
    to_do: str = ""
    is_minor: bool = False


_WORDS = {
    WarningKind.SCALED: _Words(
        "Some numbers in the file are {divisor:,} times bigger than what Excel shows",
        "A script reads the big number.",
        "Check the unit before you use them.",
    ),
    WarningKind.HIDDEN: _Words(
        "There is hidden content in Excel",
        "A script reads the hidden cells too.",
        "Decide if you want them in your table.",
    ),
    WarningKind.FILLER: _Words(
        "{value} may be a code for missing data, and not a real number",
        "A script would use it as if it were real.",
        "If it means missing data, read it as empty.",
    ),
    WarningKind.FILLER_SUM: _Words(
        "Some totals may add numbers that mean missing data",
        "These totals would be wrong.",
        "Check them before you use them.",
    ),
    WarningKind.NOT_CALCULATED: _Words(
        "Some formulas have no result saved in the file",
        "A script reads them as empty.",
        "Open the file in Excel and save it.",
    ),
    WarningKind.OLD_RESULT: _Words(
        "Some formulas may have an old or wrong result",
        "The file asks Excel to calculate them again, and a script reads what is "
        "saved.",
        "Open the file in Excel and save it.",
    ),
    WarningKind.EMPTY_TEXT: _Words(
        "Some cells have an empty text",
        "They may be formulas that were never calculated.",
        "Open the file in Excel to check.",
    ),
    WarningKind.MACROS: _Words(
        "A sheet with macros was not read",
        "What it has is not shown here.",
    ),
    WarningKind.EMPTY_ZERO: _Words(
        "Some zeros look like empty cells in Excel",
        "A script reads a zero, and it could be missing data.",
        "Check if they are zeros.",
    ),
    WarningKind.IMPOSSIBLE_DATE: _Words(
        "Some cells should be dates, but no date is possible with their number",
        "A script reads a number or fails.",
        "Check them in Excel.",
    ),
    WarningKind.COVERED: _Words(
        "Some content is under merged cells, so Excel does not show it",
        "A script reads it.",
        "See if it belongs to the table.",
    ),
    WarningKind.NO_FORMAT: _Words(
        "Some cells look empty in Excel, but they have content",
        "A script reads it.",
        "See if it belongs to the table.",
    ),
    WarningKind.SHORT_ROW: _Words(
        "Some rows are too short to be seen in Excel, but a script reads them",
        is_minor=True,
    ),
    WarningKind.SAME_COLOR: _Words(
        "Some content has the color of its background, but a script reads it",
        is_minor=True,
    ),
}


def find_notes(
    book: Book, only: Sheet | None = None, more: Sequence[BookWarning] = ()
) -> list[Note]:
    sheets = [only] if only else book.sheets
    by_name = {sheet.name: sheet for sheet in sheets}
    groups: dict[str, list[BookWarning]] = {}
    for warning in [*more, *book.warnings]:
        if warning.sheet is None or warning.sheet in by_name:
            groups.setdefault(warning.message, []).append(warning)

    order = list(_WORDS)
    hidden = _explain_hidden(sheets)
    found: list[tuple[int, Note]] = []
    for warnings in groups.values():
        kind = warnings[0].kind
        if kind is WarningKind.HIDDEN and hidden:
            continue
        place = order.index(kind) if kind in _WORDS else len(order)
        found.append((place, _explain(warnings, sheets, by_name)))
    if hidden:
        found.append((order.index(WarningKind.HIDDEN), hidden))
    if outside := _explain_outside(sheets):
        place = order.index(WarningKind.FILLER_SUM)
        found.append((len(order) if outside.is_minor else place, outside))
    found.sort(key=lambda item: (item[1].is_minor, item[0]))
    return [note for _, note in found]


def group_sheets(book: Book) -> list[SheetGroup]:
    similar = find_similar(book.sheets)
    groups: dict[tuple, list[Sheet]] = {}
    for sheet in book.sheets:
        base = similar.get(sheet.name)
        key = (base.name if base else sheet.name, sheet.visibility)
        groups.setdefault(key, []).append(sheet)
    return [SheetGroup(_name_group(group), group) for group in groups.values()]


def pick_example(book: Book, notes: Iterable[Note]) -> tuple[Sheet, list[Cell]] | None:
    with_data = {}
    for sheet in book.sheets:
        if sheet.visibility is Visibility.VISIBLE and _find_data_rows(sheet):
            with_data[sheet.name] = sheet
    names = [n for note in notes if not note.is_minor for n in note.sheets]
    chosen = next((with_data[name] for name in names if name in with_data), None)
    chosen = chosen or next(iter(with_data.values()), None)
    if chosen is None:
        filled = [sheet for sheet in book.sheets if sheet.cells]
        filled.sort(key=lambda sheet: sheet.visibility is not Visibility.VISIBLE)
        if not filled:
            return None
        chosen = filled[0]

    rows, _ = find_visible_rows(chosen)
    data = _find_data_rows(chosen)
    if data:
        above = [row for row in rows if row < data[0]][-_MAX_ROWS_ABOVE:]
        shown = [*above, *data[:_MAX_DATA_ROWS]]
    else:
        shown = list(rows)[:_MAX_ROWS_ABOVE]
    return chosen, [cell for row in shown for cell in rows[row]]


def _explain(
    warnings: list[BookWarning], sheets: Sequence[Sheet], by_name: dict[str, Sheet]
) -> Note:
    first = warnings[0]
    names = tuple(w.sheet for w in warnings if w.sheet is not None)
    places = {w.sheet: _join_cells(w.cells) for w in warnings if w.sheet is not None}
    where = _say_where(places, sheets)
    if first.kind is WarningKind.EXTENSION:
        text = first.message.removesuffix(".")
        return Note(f"{text}. Other programs may refuse it", is_minor=True)
    words = _WORDS.get(first.kind)
    if words is None or not first.cells:
        title = words.title if words else first.message.removesuffix(".")
        return Note(
            title,
            where=where,
            why=words.why if words else "",
            to_do=words.to_do if words else "",
            sheets=names,
        )

    sheet = by_name[first.sheet]
    cells = {cell.coordinate: cell for cell in sheet.cells.values()}
    has_many = len(sheets) > 1
    cell = cells.get(first.cells[0])
    if cell is None:
        place = _name_place(first.cells[0], sheet, has_many)
        example = f"{place} has an empty text"
        return Note(
            words.title,
            example,
            where,
            words.why,
            words.to_do,
            words.is_minor,
            names,
        )
    title, to_do = words.title, words.to_do
    if first.kind is WarningKind.SCALED:
        divisor = find_divisor(cell.number_format)
        big = (cells[c] for c in first.cells if cells[c].value >= divisor)
        cell = next(big, cell)
        title = title.format(divisor=divisor)
        example = f"{_name_place(cell.coordinate, sheet, has_many)}: "
        if shown := _format_scaled(cell):
            example += f"Excel shows {shown}, and "
        example += f"the file has {_format_whole(cell.value)}"
        if unit := _find_unit(sheet):
            to_do = f'Check it against the unit in the title: "{unit}"'
    else:
        if first.kind is WarningKind.FILLER:
            title = title.format(value=_format_whole(cell.value))
        example = _give_example(cell, sheet, has_many)
    return Note(title, example, where, words.why, to_do, words.is_minor, names)


def _explain_hidden(sheets: Sequence[Sheet]) -> Note | None:
    found = {sheet.name: blocks for sheet in sheets if (blocks := find_hidden(sheet))}
    if not found:
        return None
    blocks = [block for group in found.values() for block in group]
    words = _WORDS[WarningKind.HIDDEN]
    title = words.title
    if any(block.looks_like_table for block in blocks):
        title = "Part of the table is hidden in Excel"
    elif all(block.where == "the whole sheet" for block in blocks):
        title = "There are hidden sheets in Excel"
    name = next(iter(found))
    sheet = next(sheet for sheet in sheets if sheet.name == name)
    first = found[name][0].first
    is_whole = sheet.visibility is not Visibility.VISIBLE
    hidden = [c for c in sheet.cells.values() if is_whole or sheet.is_hidden(c)]
    cell = next(
        (c for c in hidden if c.type is CellType.NUMBER and c.value),
        next(c for c in hidden if c.coordinate == first),
    )
    return Note(
        title,
        f"{_give_example(cell, sheet, len(sheets) > 1)}, and you do not see it",
        _say_where({n: [b.where for b in group] for n, group in found.items()}, sheets),
        words.why,
        words.to_do,
        sheets=tuple(found),
    )


def _explain_outside(sheets: Sequence[Sheet]) -> Note | None:
    areas = {}
    for sheet in sheets:
        area = describe_print_area(sheet)
        if area and area["cells_outside"]:
            areas[sheet.name] = area
    going_on = {name: a for name, a in areas.items() if a["next_columns"]}
    if not areas:
        return None
    if not going_on:
        places = {
            name: [f"{count(a['cells_outside'], 'cell')} from {a['first_outside']}"]
            for name, a in areas.items()
        }
        return Note(
            "Some cells are outside of what Excel prints: they may be only notes",
            where=_say_where(places, sheets),
            is_minor=True,
            sheets=tuple(areas),
        )
    name, area = next(iter(going_on.items()))
    sheet = next(sheet for sheet in sheets if sheet.name == name)
    outside = next(
        cell
        for cell in sheet.cells.values()
        if cell.coordinate == area["first_outside"]
    )
    printed = ", ".join(area["ranges"])
    places = {}
    for key, value in going_on.items():
        columns = value["next_columns"]
        is_one = len(columns) == 1 and ":" not in columns[0]
        places[key] = [f"{'column' if is_one else 'columns'} {', '.join(columns)}"]
    return Note(
        "The table may go on outside of the part that Excel prints",
        f"{_give_example(outside, sheet, len(sheets) > 1)}, and Excel prints {printed}",
        _say_where(places, sheets),
        "If you take only the printed part, there may be columns missing.",
        "See if these columns are part of the table.",
        sheets=tuple(going_on),
    )


def _say_where(places: dict[str, list[str]], sheets: Sequence[Sheet]) -> str:
    if not places:
        return ""
    lists = list(places.values())
    if len(sheets) == 1:
        return _some(lists[0])
    names = [f'"{name}"' for name in places]
    total = f"all {len(sheets)} sheets"
    if len(places) < len(sheets):
        total = f"{len(places)} of {len(sheets)} sheets"
    if all(cells == lists[0] for cells in lists):
        if len(places) == 1:
            total = f"sheet {names[0]}"
        elif len(places) < len(sheets):
            total += f" ({_some(names)})"
        return f"{total}, {_some(lists[0])}" if lists[0] else total
    shown = [
        f"{name} {_some(cells, 1)}" for name, cells in zip(names, lists, strict=True)
    ]
    more = len(shown) - _MAX_PLACES
    end = f"; and {more:,} more" if more > 0 else ""
    return f"{total}: {'; '.join(shown[:_MAX_PLACES])}{end}"


def _some(items: Sequence[str], limit: int = _MAX_PLACES) -> str:
    if more := max(0, len(items) - limit):
        return f"{', '.join(items[:limit])} and {more:,} more"
    return join_words(items)


def _join_cells(coordinates: Iterable[str]) -> list[str]:
    rows: dict[int, list[int]] = {}
    for coordinate in coordinates:
        cell = Range.parse(coordinate)
        rows.setdefault(cell.first_row, []).append(cell.first_column)
    blocks: list[Range] = []
    last: dict[tuple[int, int], int] = {}
    for row, columns in sorted(rows.items()):
        current = {}
        for first, end in _find_runs(sorted(columns)):
            index = last.get((first, end))
            if index is not None and blocks[index].last_row == row - 1:
                blocks[index] = Range(blocks[index].first_row, first, row, end)
            else:
                index = len(blocks)
                blocks.append(Range(row, first, row, end))
            current[first, end] = index
        last = current
    return [
        str(block) if len(set(str(block).split(":"))) > 1 else str(block).split(":")[0]
        for block in blocks
    ]


def _find_runs(numbers: list[int]) -> Iterator[tuple[int, int]]:
    first = previous = numbers[0]
    for number in numbers[1:]:
        if number != previous + 1:
            yield first, previous
            first = number
        previous = number
    yield first, previous


def _name_group(sheets: list[Sheet]) -> str:
    names = [sheet.name for sheet in sheets]
    first, last = sheets[0].position, sheets[-1].position
    if len(names) >= _MAX_PLACES and last - first == len(names) - 1:
        return f"{names[0]} to {names[-1]}"
    more = len(names) - _MAX_NAMES
    end = f" and {more:,} more" if more > 0 else ""
    return ", ".join(names[:_MAX_NAMES]) + end


def _give_example(cell: Cell, sheet: Sheet, has_many: bool) -> str:
    where = _name_place(cell.coordinate, sheet, has_many)
    if cell.type is CellType.NOT_CALCULATED:
        return f"{where} has a formula without a result"
    return f"{where} has {_format(cell.value)}"


def _name_place(coordinate: str, sheet: Sheet, has_many: bool) -> str:
    return f'{coordinate} of "{sheet.name}"' if has_many else coordinate


def _format(value: CellValue) -> str:
    if isinstance(value, str):
        text = " ".join(value.split())
        return f'"{text[:_MAX_TEXT]}{"…" if len(text) > _MAX_TEXT else ""}"'
    if isinstance(value, bool):
        return str(value).upper()
    if isinstance(value, int | float):
        return _format_whole(value)
    if isinstance(value, datetime) and value.time() == time():
        return str(value.date())
    return str(value)


def _format_whole(value: int | float) -> str:
    if isinstance(value, float) and "e" in repr(value):
        return repr(value)
    if isinstance(value, int) and value in _YEARS:
        return str(value)
    return f"{Decimal(repr(value)):,}".removesuffix(".0")


def _format_scaled(cell: Cell) -> str | None:
    number_format = LITERAL.sub("", cell.number_format).split(";")[0]
    found = _PLAIN_FORMAT.fullmatch(number_format)
    if not found or cell.value < 0:
        return None
    # Excel rounds a half up, and Python to the even number.
    unit = Decimal(1).scaleb(-len(found[1] or ""))
    number = Decimal(repr(cell.value)) / find_divisor(cell.number_format)
    return f"{number.quantize(unit, ROUND_HALF_UP):,}"


def _find_unit(sheet: Sheet) -> str | None:
    for (row, _), cell in sorted(sheet.cells.items()):
        if row > _MAX_TITLE_ROW:
            break
        if isinstance(cell.value, str) and _UNIT.search(cell.value):
            return " ".join(cell.value.split())
    return None


def _find_data_rows(sheet: Sheet) -> list[int]:
    return [
        row
        for row, cells in find_visible_rows(sheet)[0].items()
        if sum(
            cell.type is CellType.NUMBER and cell.value not in _YEARS for cell in cells
        )
        >= _MIN_NUMBERS_IN_ROW
    ]
