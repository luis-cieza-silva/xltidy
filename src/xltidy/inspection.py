"""Describe a workbook in a size that fits in the context of an agent.

Each function returns plain data, ready for JSON. `render` turns the same data into
text, so both outputs always say the same. The only numbers that the text leaves out are
the ones marked as `left_out`, and `show_cells` marks them only if it is asked to.
"""

import json
import re
from bisect import bisect_right
from collections import Counter
from collections.abc import Iterable
from dataclasses import asdict, replace
from datetime import date, datetime, time, timedelta
from itertools import groupby
from string import ascii_uppercase, digits

from openpyxl.utils import (
    column_index_from_string,
    get_column_letter,
    range_boundaries,
)

from xltidy._conversions import is_blank
from xltidy._dates import is_period
from xltidy._shared import is_invisible
from xltidy.book import Book, BookWarning, Cell, CellType, Range, Sheet
from xltidy.hidden import HiddenBlock, find_hidden, join_consecutive
from xltidy.similar_sheets import Change, Kind, compare_sheets, find_similar

DEFAULT_CELL_LIMIT = 1_000
# In characters, about 5,000 tokens. Many agents cut a longer output.
_MAX_SIZE = 12_000
# Rows shown from the top and the bottom of each sheet, from more to less detail.
# The bottom is where notes, sources and totals usually are. The last number is how many
# changes to show, if the sheet has the layout of another one.
_SAMPLE_SIZES = [(10, 3, 40), (6, 2, 20), (4, 1, 10), (2, 0, 5), (0, 0, 0)]
_MAX_SAMPLE_CELLS_PER_ROW = 8
_MAX_SAMPLE_TEXT = 100
_MAX_LISTED = 10
_MAX_LISTED_IN_DETAIL = 100
_MAX_EXAMPLES = 5
# With fewer cells, the marks are shorter next to each one.
_MIN_SHARED_MARKS = 3
# In a shorter run of numbers, leaving out the middle saves nothing.
_MIN_LONG_RUN = 4

# "3", "-1", "sheet3" or "sheet-1".
_SHEET_POSITION = re.compile(r"(?:sheet)?(-?\d+)", re.IGNORECASE)


# The sheets with the layout of another one, by name: that one, and what changes.
_Changes = dict[str, tuple[Sheet, list[Change]]]


class RequestError(Exception):
    """The sheet or range asked for does not exist. The message is for the user."""


def summarize(book: Book) -> dict:
    """Describe every sheet, with a sample of its cells.

    If a sheet has the layout of another one, show what changes and not a sample.
    """
    changes = _find_changes(book)
    followers = Counter(base.name for base, _ in changes.values())

    def describe(sheet: Sheet, size: tuple[int, int, int]) -> dict:
        head, tail, max_changes = size
        if sheet.name in changes:
            is_whole = size == _SAMPLE_SIZES[0]
            limits = () if is_whole else (_MAX_LISTED, _MAX_SAMPLE_TEXT)
            described = _describe_changes(*changes[sheet.name], max_changes, *limits)
        else:
            described = _sample(sheet, head, tail)
            if count := followers[sheet.name]:
                described["sheets_with_this_layout"] = count
        return _describe(sheet) | described

    def fits() -> bool:
        return len(render(summary)) <= _MAX_SIZE

    summary = {
        "file": book.name,
        "type": str(book.file_type),
        "warnings": _group_warnings(book.warnings),
    }
    for size in _SAMPLE_SIZES:
        summary["sheets"] = [describe(sheet, size) for sheet in book.sheets]
        if fits():
            break
    else:
        # Too many sheets even without samples: leave only their names.
        summary["sheets"] = [
            {"name": sheet.name, "position": sheet.position} for sheet in book.sheets
        ]
        summary["omitted"] = (
            "There are too many sheets to describe here. Use --sheet NAME to see one, "
            "and --list-sheets to see which ones have the same layout."
        )
        return summary

    # Use the space left first to show all that changes in the sheets where it is
    # little, and then for longer samples of the others.
    most = _SAMPLE_SIZES[0][2]
    few = {name for name, (_, found) in changes.items() if len(found) <= most}
    whole = {sheet.name for sheet in book.sheets if sheet.name not in changes}
    for names in (few, whole):
        for index, sheet in enumerate(book.sheets):
            if sheet.name not in names:
                continue
            smaller = summary["sheets"][index]
            summary["sheets"][index] = describe(sheet, _SAMPLE_SIZES[0])
            if not fits():
                summary["sheets"][index] = smaller
                break
    return summary


def show_differences(book: Book, sheet_name: str | None = None) -> dict:
    """Describe everything that changes in the sheets with the layout of another one."""
    changes = _find_changes(book)
    if not changes:
        raise RequestError(
            "No sheet has the same layout as another one. Use --sheet NAME to see each."
        )
    notices, sheets = [], [s for s in book.sheets if s.name in changes]
    if sheet_name is not None:
        sheet, notices = _find_sheet(book, sheet_name)
        if sheet.name not in changes:
            raise RequestError(
                f"The sheet {sheet.name!r} is not compared with another one. Use "
                f"--sheet {_quote(sheet.name)} without --differences to see its cells."
            )
        sheets = [sheet]

    result = {
        "file": book.name,
        "type": str(book.file_type),
        "warnings": _group_warnings(notices),
        "only_differences": True,
        "sheets": [],
    }
    for number, sheet in enumerate(sheets):
        described = _describe(sheet) | _describe_changes(*changes[sheet.name])
        result["sheets"].append(described)
        if len(render(result)) > _MAX_SIZE:
            result["sheets"].pop()
            if not number:
                result["sheets"].append(_fit_changes(result, sheet, changes))
                number = 1
            if number == len(sheets):
                break
            names = ", ".join(_quote(s.name) for s in sheets[number:])
            result["omitted"] = (
                f"Showing {number} of {len(sheets)} sheets. Use --differences --sheet "
                f"NAME to see each of the others: {names}."
            )
            break
    return result


def _fit_changes(result: dict, sheet: Sheet, changes: _Changes) -> dict:
    """Describe the changes of a sheet that has too many, and where the rest are."""
    base, found = changes[sheet.name]
    # The ranges are short, and they say where the table is.
    ranges = [change for change in found if change.kind is not Kind.VALUE]
    values = [change for change in found if change.kind is Kind.VALUE]
    used = sheet.used_range

    def describe(count: int, max_places: int | None) -> dict:
        shown = values[: max(0, count - len(ranges))] + ranges[:count]
        described = _describe_changes(base, shown, None, max_places)
        left_out = values[max(0, count - len(ranges)) :]
        first_row = used.first_row
        if left_out and count >= len(ranges) and max_places is None:
            first_row = _find_row(left_out[0].places[0])
        described["changes"]["left_out"] = len(found) - len(shown)
        described["changes"]["rest"] = str(replace(used, first_row=first_row))
        return _describe(sheet) | described

    def measure(count: int, max_places: int | None) -> int:
        return len(render(result | {"sheets": [describe(count, max_places)]}))

    # Do not cut a row in half: whoever goes on from the next one would not know it.
    ends = [
        len(ranges) + n
        for n in range(1, len(values))
        if _find_row(values[n].places[0]) != _find_row(values[n - 1].places[0])
    ]
    ends = [*range(1, len(ranges) + 1), *ends, len(found)]
    for max_places in (None, _MAX_LISTED):
        fitting = bisect_right(ends, _MAX_SIZE, key=lambda n: measure(n, max_places))
        count = ends[max(0, fitting - 1)]
        if count >= len(ranges):
            break
    return describe(count, max_places)


def list_sheets(book: Book) -> dict:
    """Describe only how many sheets there are, and the basics of each one."""
    similar = find_similar(book.sheets)
    return {
        "file": book.name,
        "type": str(book.file_type),
        "count": len(book.sheets),
        "sheets": [
            {
                "position": sheet.position,
                "name": sheet.name,
                "visibility": str(sheet.visibility),
                "is_chart": sheet.is_chart,
                "used_range": str(sheet.used_range) if sheet.used_range else None,
                "cells_with_content": len(sheet.cells),
            }
            | _name_layout(similar.get(sheet.name))
            for sheet in book.sheets
        ],
    }


def show_cells(
    book: Book,
    sheet_name: str | None,
    cell_range: str | None,
    limit: int | None = None,
    *,
    short_numbers: bool = False,
) -> dict:
    """Describe one sheet, with all the cells in the range up to the limit.

    Without a limit, the text has a maximum size too. With `short_numbers`, the text has
    only the first and the last number of each long run in a row.
    """
    sheet, notices = _find_sheet(book, sheet_name)
    if cell_range is None:
        block = sheet.used_range
    else:
        block = _parse_range(cell_range, sheet)
    cells = [
        cell
        for position, cell in sorted(sheet.cells.items())
        if block is not None and position in block
    ]
    described = [
        _describe_cell(cell) | ({"hidden": True} if sheet.is_hidden(cell) else {})
        for cell in cells
    ]
    if short_numbers:
        _leave_out_numbers(described)
    basics = {
        "file": book.name,
        "type": str(book.file_type),
        "warnings": _group_warnings([*notices, *book.warnings], sheet),
        "sheets": [_describe(sheet, max_listed=_MAX_LISTED_IN_DETAIL)],
        "range": str(block) if block else None,
    }

    def show(count: int) -> dict:
        shown = cells[:count]
        result = basics | {"cells": described[:count]}
        if len(shown) < len(cells):
            rest = cells[len(shown)]
            options = f"--limit {len(cells)} to see all"
            if rest.row != shown[-1].row:
                next_range = Range(
                    rest.row, block.first_column, block.last_row, block.last_column
                )
                options = f"--range {next_range} to see the rest, or {options}"
            result["omitted"] = (
                f"Showing {len(shown):,} of {_count_cells(len(cells))}. Use {options}."
            )
        return result

    # A row can have hundreds of numbers that are left out, so there only the size of
    # the text matters.
    most = min(
        len(cells), limit or (len(cells) if short_numbers else DEFAULT_CELL_LIMIT)
    )
    # Do not cut a row in half, unless it is the only one.
    ends = [n for n in range(1, most) if cells[n].row != cells[n - 1].row]
    if most == len(cells) or not ends or cells[most].row != cells[most - 1].row:
        ends.append(most)
    if limit is None:
        fitting = bisect_right(ends, _MAX_SIZE, key=lambda n: len(render(show(n))))
        ends = ends[: max(1, fitting)]
    return show(ends[-1])


def render(data: dict) -> str:
    """Turn the data of the functions above into text."""
    if "count" in data:
        return _render_list(data)
    formats = _name_formats(data)
    count = len(data["sheets"])
    lines = [f"{data['file']} ({data['type']})"]
    if "only_differences" in data:
        lines[0] += ", only what changes between the sheets with the same layout"
    elif "cells" not in data:
        lines[0] += f", {count} {'sheet' if count == 1 else 'sheets'}"
    for warning in data["warnings"]:
        lines.append(f"Warning: {warning['message']}")
        if "cells" in warning:
            lines.append(
                f"  {_count_cells(warning['cells'])}: {_listed(warning['examples'])}"
            )
        if "sheets" in warning:
            lines.append(f"  Sheets: {_listed(warning['sheets'])}")
    if formats:
        lines.append("Number formats, marked after each value:")
        lines += [f"  {name}: {code}" for code, name in formats.items()]

    for sheet in data["sheets"]:
        lines += _render_sheet(sheet, formats)
    if "cells" in data:
        where = f" in {data['range']}" if data["range"] else ""
        lines += ["", f"Cells{where}:" if data["cells"] else f"No cells{where}."]
        if any("left_out" in cell for cell in data["cells"]):
            # Agents say that they need the figures, and then read every one.
            lines.append(
                "  (Long runs of numbers show only the first and the last one. A "
                "recipe copies them and check compares each one, so you do not need to "
                "read them. To see them, add --all-numbers.)"
            )
        lines += _render_rows(data["cells"], formats)
    if "omitted" in data:
        lines += ["", data["omitted"]]
    return "\n".join(lines)


def _find_sheet(book: Book, wanted: str | None) -> tuple[Sheet, list[BookWarning]]:
    """Find a sheet by its name or its position.

    A name that looks like a position, such as "2005" or "Sheet1", wins. Return a
    warning when the position would have given another sheet.
    """
    names = ", ".join(repr(sheet.name) for sheet in book.sheets)
    if wanted is None:
        if len(book.sheets) == 1:
            return book.sheets[0], []
        raise RequestError(f"Use --sheet to choose one of these sheets: {names}.")

    # Excel does not allow two names that differ only in capital letters.
    by_name = next(
        (s for s in book.sheets if s.name.casefold() == wanted.casefold()), None
    )
    by_position = None
    if match := _SHEET_POSITION.fullmatch(wanted):
        position = int(match[1])
        index = position - 1 if position > 0 else position
        if position and -len(book.sheets) <= index < len(book.sheets):
            by_position = book.sheets[index]

    if by_name is None and by_position is None:
        raise RequestError(
            f"There is no sheet with the name or position {wanted!r}. The file has "
            f"{len(book.sheets)}: {names}."
        )
    if by_name and by_position and by_name is not by_position:
        message = (
            f"{wanted!r} is the name of a sheet and also a position. This is the sheet "
            f"with that name; the one in that position is {by_position.name!r}."
        )
        return by_name, [BookWarning(message)]
    return by_name or by_position, []


def _parse_range(text: str, sheet: Sheet) -> Range:
    try:
        left, top, right, bottom = range_boundaries(text.upper())
        if not (left or top):
            raise ValueError("The range is empty.")
        if (left or 1) > (right or left or 1) or (top or 1) > (bottom or top or 1):
            raise ValueError("The end is before the start.")
    except (ValueError, TypeError) as error:
        raise RequestError(
            f"{text!r} is not a valid range. Use one such as A1:F40, B:D or 5:10."
        ) from error
    # Whole columns or rows, such as B:D, have no limits on the other side.
    used = sheet.used_range or Range(1, 1, 1, 1)
    return Range(
        top or used.first_row,
        left or used.first_column,
        bottom or used.last_row,
        right or used.last_column,
    )


def _describe(sheet: Sheet, max_listed: int = _MAX_LISTED) -> dict:
    description = {
        "name": sheet.name,
        "position": sheet.position,
        "visibility": str(sheet.visibility),
        "is_chart": sheet.is_chart,
        "used_range": str(sheet.used_range) if sheet.used_range else None,
        "cells_with_content": len(sheet.cells),
    }
    if sheet.print_areas:
        # Without the hidden cells, which are described on their own.
        outside = [
            position
            for position, cell in sheet.cells.items()
            if not sheet.is_printed(cell)
            and not sheet.is_hidden(cell)
            and _has_content([cell])
        ]
        description["print_area"] = {
            "ranges": [str(area) for area in sheet.print_areas],
            "cells_outside": len(outside),
            "first_outside": sheet.cells[min(outside)].coordinate if outside else None,
            # The table goes on there if the area is old, as with newer years.
            "next_columns": _join_consecutive(
                sorted(_find_next_columns(sheet)), get_column_letter
            ),
        }
    if sheet.merged:
        description["merged"] = _some(map(str, sheet.merged), max_listed)
    if sheet.hidden_rows:
        description["hidden_rows"] = _some(
            _join_consecutive(sheet.hidden_rows, str), max_listed
        )
    if sheet.hidden_columns:
        description["hidden_columns"] = _some(
            _join_consecutive(sheet.hidden_columns, get_column_letter), max_listed
        )
    if blocks := find_hidden(sheet):
        description["hidden_content"] = {
            "shown": [asdict(block) for block in blocks[:max_listed]],
            "left_out": max(0, len(blocks) - max_listed),
        }
    return description


def _find_changes(book: Book) -> _Changes:
    similar = find_similar(book.sheets)
    return {
        sheet.name: (base, compare_sheets(base, sheet))
        for sheet in book.sheets
        if (base := similar.get(sheet.name))
    }


def _name_layout(base: Sheet | None) -> dict:
    return {"same_layout_as": base.name} if base else {}


def _describe_changes(
    base: Sheet,
    changes: list[Change],
    max_changes: int | None = None,
    max_places: int | None = None,
    max_text: int | None = None,
) -> dict:
    """Describe what changes in a sheet, with all of it if there are no limits."""
    shown = changes[:max_changes]
    return _name_layout(base) | {
        "changes": {
            "shown": [
                {"change": str(change.kind), "cells": _some(change.places, max_places)}
                | _describe_common(change, max_text)
                for change in shown
            ],
            "left_out": len(changes) - len(shown),
        }
    }


def _describe_common(change: Change, max_text: int | None) -> dict:
    """Describe what is the same in all the cells of a change."""
    if change.cell is None:
        return {}
    description = _describe_cell(change.cell, max_text)
    del description["cell"]
    if change.kind is Kind.MARKS:
        del description["value"], description["type"]
    return description


def _find_next_columns(sheet: Sheet) -> set[int]:
    """Return the visible columns with content right next to the print areas.

    An empty column ends them: it often separates the table from the calculations.
    """
    found = set()
    for area in sheet.print_areas:
        filled = {
            cell.column
            for cell in sheet.cells.values()
            if area.first_row <= cell.row <= area.last_row and _has_content([cell])
        }
        for column, step in [(area.last_column + 1, 1), (area.first_column - 1, -1)]:
            while column in filled:
                found.add(column)
                column += step
    return {
        column
        for column in found - sheet.hidden_columns
        if not any(a.first_column <= column <= a.last_column for a in sheet.print_areas)
    }


def _sample(sheet: Sheet, head: int, tail: int) -> dict:
    """Return the first and last visible rows of a sheet.

    A row with only spaces looks empty, and would take the place of a note or a total.
    So would the calculations far from the print area, if there is one. The notes below
    it are often outside too, so only the columns of the area matter, and the ones right
    next to it, because an old area can leave out the newest data.
    """
    rows: dict[int, list[Cell]] = {}
    shown = [
        cell for _, cell in sorted(sheet.cells.items()) if not sheet.is_hidden(cell)
    ]
    next_columns = _find_next_columns(sheet)
    # The print area can be somewhere else, by mistake.
    printed = [
        cell
        for cell in shown
        if cell.column in next_columns
        or any(
            area.first_column <= cell.column <= area.last_column
            for area in sheet.print_areas
        )
    ]
    is_partial = _has_content(printed) and len(printed) < len(shown)
    for cell in printed if is_partial else shown:
        rows.setdefault(cell.row, []).append(cell)
    rows = {number: cells for number, cells in rows.items() if _has_content(cells)}
    if not rows:
        return {}
    numbers = list(rows)
    if len(numbers) > head + tail:
        numbers = numbers[:head] + (numbers[-tail:] if tail else [])

    cells = []
    skipped = {}
    for number in numbers:
        shown = rows[number][:_MAX_SAMPLE_CELLS_PER_ROW]
        cells += [_describe_cell(cell, _MAX_SAMPLE_TEXT) for cell in shown]
        if len(shown) < len(rows[number]):
            skipped[str(number)] = len(rows[number]) - len(shown)
    return {
        "sample": {
            "rows_shown": len(numbers),
            "visible_rows": len(rows),
            "only_print_columns": is_partial,
            "cells": cells,
            # How many cells are left out of each row.
            "cells_left_out": skipped,
        }
    }


def _has_content(cells: list[Cell]) -> bool:
    return any(
        not is_blank(cell.value) or cell.type is CellType.NOT_CALCULATED
        for cell in cells
    )


def _describe_cell(cell: Cell, max_text: int | None = None) -> dict:
    description = {
        "cell": cell.coordinate,
        "value": _plain_value(cell.value),
        "type": str(cell.type),
    }
    if max_text and isinstance(cell.value, str) and len(cell.value) > max_text:
        description["value"] = cell.value[:max_text]
        description["characters_left_out"] = len(cell.value) - max_text
    if cell.bold:
        description["bold"] = True
    if cell.indent:
        description["indent"] = cell.indent
    if is_invisible(cell):
        description["invisible"] = True
    if cell.number_format != "General":
        description["number_format"] = cell.number_format
    return description


def _leave_out_numbers(cells: list[dict]) -> None:
    """Mark the numbers between the first and the last one of each long run in a row.

    Everything that says something about the table ends a run: a text, a period, an
    empty cell, or another format or mark.
    """
    run: list[dict] = []
    last = None
    for cell in [*cells, None]:
        # Where it is, and what the cells of a run have in common.
        this = None
        if cell and cell["type"] == CellType.NUMBER and not is_period(cell["value"]):
            marks = {k: v for k, v in cell.items() if k not in ("cell", "value")}
            this = (_find_row(cell["cell"]), _find_column(cell["cell"]), marks)
        if not (this and last and this == (last[0], last[1] + 1, last[2])):
            if len(run) >= _MIN_LONG_RUN:
                for middle in run[1:-1]:
                    middle["left_out"] = True
            run = []
        if this:
            run.append(cell)
        last = this


def _plain_value(value):
    if isinstance(value, datetime | date | time):
        return value.isoformat()
    if isinstance(value, timedelta):
        minutes, seconds = divmod(value.total_seconds(), 60)
        hours, minutes = divmod(int(minutes), 60)
        return f"{hours}:{minutes:02}:{seconds:02.0f}"
    return value


def _group_warnings(
    warnings: list[BookWarning], only: Sheet | None = None
) -> list[dict]:
    """Join equal warnings from several sheets."""
    groups: dict[str, dict] = {}
    for warning in warnings:
        if only and warning.sheet not in (None, only.name):
            continue
        group = groups.setdefault(warning.message, {"message": warning.message})
        if warning.sheet is not None:
            group.setdefault("sheets", []).append(warning.sheet)
        if warning.cells:
            group["cells"] = group.get("cells", 0) + len(warning.cells)
            # From the first sheet, to say where to look.
            group.setdefault("examples", list(warning.cells))
    for group in groups.values():
        if "sheets" in group:
            group["sheets"] = _some(group["sheets"], limit=30)
        if "examples" in group:
            examples = group["examples"][:_MAX_EXAMPLES]
            group["examples"] = {
                "shown": examples,
                "left_out": group["cells"] - len(examples),
            }
    return list(groups.values())


def _some(items: Iterable[str], limit: int | None) -> dict:
    items = list(items)
    shown = items[:limit]
    return {"shown": shown, "left_out": len(items) - len(shown)}


def _join_consecutive(numbers: set[int], name) -> list[str]:
    """Turn {1, 2, 3, 7} into ["1:3", "7"]."""
    return [
        name(first) if first == last else f"{name(first)}:{name(last)}"
        for first, last in join_consecutive(numbers)
    ]


def _name_formats(data: dict) -> dict[str, str]:
    """Give each number format a short name, because they repeat in many cells."""
    cells = list(data.get("cells", []))
    for sheet in data["sheets"]:
        cells += sheet.get("sample", {}).get("cells", [])
        cells += sheet.get("changes", {}).get("shown", [])
    codes = dict.fromkeys(c["number_format"] for c in cells if "number_format" in c)
    return {code: f"f{number}" for number, code in enumerate(codes, start=1)}


def _render_list(data: dict) -> str:
    count = data["count"]
    sheets = "1 sheet" if count == 1 else f"{count} sheets"
    lines = [f"{data['file']} ({data['type']}), {sheets}"]
    for sheet in data["sheets"]:
        content = f"{sheet['used_range']}, {_count_cells(sheet['cells_with_content'])}"
        if sheet["is_chart"]:
            content = "chart"
        elif not sheet["used_range"]:
            content = "empty"
        if sheet["visibility"] != "visible":
            content += f", {sheet['visibility']}"
        if "same_layout_as" in sheet:
            content += f", same layout as {_quote(sheet['same_layout_as'])}"
        lines.append(f"  {sheet['position']}: {_quote(sheet['name'])}, {content}")
    return "\n".join(lines)


def _render_sheet(sheet: dict, formats: dict[str, str]) -> list[str]:
    title = f"Sheet {sheet['position']}: {_quote(sheet['name'])}"
    if "visibility" not in sheet:
        return [title]
    if sheet["visibility"] != "visible":
        title += f" ({sheet['visibility']})"
    if sheet["is_chart"]:
        return ["", f"{title}, a chart without cells"]
    if not sheet["used_range"]:
        return ["", f"{title}, empty"]

    count = sheet["cells_with_content"]
    lines = ["", f"{title}, {sheet['used_range']}, {_count_cells(count)} with content"]
    if area := sheet.get("print_area"):
        ranges = ", ".join(area["ranges"])
        outside = _count_cells(area["cells_outside"])
        if area["first_outside"]:
            outside += f", from {area['first_outside']}"
        lines.append(f"  Print area: {ranges}. With content outside: {outside}")
        if area["next_columns"]:
            columns = ", ".join(area["next_columns"])
            lines.append(
                f"  The table may continue outside of the print area, in: {columns}"
            )
    for key, label in [
        ("merged", "Merged"),
        ("hidden_rows", "Hidden rows"),
        ("hidden_columns", "Hidden columns"),
    ]:
        if key in sheet:
            lines.append(f"  {label}: {_listed(sheet[key])}")
    if "hidden_content" in sheet:
        hidden = sheet["hidden_content"]
        for block in hidden["shown"]:
            lines.append(f"  Hidden content: {HiddenBlock(**block).describe()}")
        if hidden["left_out"]:
            lines.append(f"  ... {hidden['left_out']:,} more hidden blocks")
    if count := sheet.get("sheets_with_this_layout"):
        others = "1 more sheet has" if count == 1 else f"{count} more sheets have"
        # Agents say that they need the figures too, and then read every sheet.
        lines.append(
            f"  {others} this layout. Read whole only this one: a recipe copies the "
            "figures of the others, so you do not need to read them."
        )
    if sample := sheet.get("sample"):
        if sample["rows_shown"] < sample["visible_rows"]:
            where = (
                " in the columns of the print area"
                if sample["only_print_columns"]
                else ""
            )
            lines.append(
                f"  Sample: {sample['rows_shown']} of {sample['visible_rows']} visible "
                f"rows{where}. Use --sheet {_quote(sheet['name'])} to see all."
            )
        lines += _render_rows(sample["cells"], formats, sample["cells_left_out"])
    if "changes" in sheet:
        lines += _render_changes(sheet, formats)
    return lines


def _render_changes(sheet: dict, formats: dict[str, str]) -> list[str]:
    base, changes = _quote(sheet["same_layout_as"]), sheet["changes"]
    command = f"Use --differences --sheet {_quote(sheet['name'])} to see"
    if not changes["shown"]:
        if not changes["left_out"]:
            return [f"  Same layout and content as {base}."]
        count = _count_changes(changes["left_out"])
        return [f"  Same layout as {base}, with {count}. {command} them."]

    lines, row = [], None
    for change in changes["shown"]:
        where, kind = _listed(change["cells"]), change["change"]
        if kind == Kind.VALUE:
            text = _render_cell(change | {"cell": where}, formats)
            # One line for each row, as in the cells of a sheet.
            if row and row == _find_row(change["cells"]["shown"][0]):
                lines[-1] += f" | {text}"
                continue
            row = _find_row(change["cells"]["shown"][0])
        else:
            text, row = f"{kind[0].upper()}{kind[1:]}: {where}", None
            if kind == Kind.MARKS:
                marks = ", ".join(_name_marks(change, formats)) or "no marks"
                text = f"[{marks}] in {where}"
        lines.append(f"    {text}")

    is_complete = not (changes["left_out"] or "rest" in changes) and not any(
        change["cells"]["left_out"] or "characters_left_out" in change
        for change in changes["shown"]
    )
    if is_complete:
        return [f"  Same layout as {base}. Everything that changes:", *lines]
    if "rest" in changes:
        command = (
            f"Use --sheet {_quote(sheet['name'])} --range {changes['rest']} to see"
        )
    if left_out := changes["left_out"]:
        command = f"{_count_changes(left_out)} more. {command}"
    return [
        f"  Same layout as {base}. Part of what changes:",
        *lines,
        f"    {command} everything.",
    ]


def _count_changes(count: int) -> str:
    return "1 change" if count == 1 else f"{count:,} changes"


def _find_row(place: str) -> int:
    """Return 9 for "B9" or "B9:T35"."""
    return int(place.split(":")[0].lstrip(ascii_uppercase))


def _find_column(coordinate: str) -> int:
    """Return 2 for "B9"."""
    return column_index_from_string(coordinate.rstrip(digits))


def _render_rows(
    cells: list[dict], formats: dict[str, str], left_out: dict[str, int] | None = None
) -> list[str]:
    rows: dict[int, list[dict]] = {}
    for cell in cells:
        rows.setdefault(_find_row(cell["cell"]), []).append(cell)
    lines = []
    for number, row in rows.items():
        texts = _render_row(row, formats)
        if more := (left_out or {}).get(str(number)):
            texts.append(f"+{_count_cells(more)}")
        lines.append("  " + " | ".join(texts))
    return lines


def _render_row(row: list[dict], formats: dict[str, str]) -> list[str]:
    """Write each cell with its marks, or once at the end if many cells share them."""
    runs: list[tuple[list[str], list[dict]]] = []
    for cell in row:
        marks = _name_marks(cell, formats)
        if runs and marks == runs[-1][0]:
            run = runs[-1][1]
            # A range must not cover a cell that is not here, such as a hidden one.
            if _find_column(cell["cell"]) == _find_column(run[-1]["cell"]) + 1:
                run.append(cell)
                continue
        runs.append((marks, [cell]))
    texts, shared = [], []
    for marks, run in runs:
        is_shared = bool(marks) and len(run) >= _MIN_SHARED_MARKS
        for is_left_out, cells in groupby(run, key=lambda cell: "left_out" in cell):
            if is_left_out:
                texts.append(f"... {len(list(cells)):,} more numbers ...")
                continue
            texts += [
                _render_cell(cell, formats, with_marks=not is_shared) for cell in cells
            ]
        if is_shared:
            where = f"{run[0]['cell']}:{run[-1]['cell']}"
            shared.append(f"[{', '.join(marks)}] in {where}")
    return texts + shared


def _render_cell(cell: dict, formats: dict[str, str], *, with_marks=True) -> str:
    value = cell["value"]
    if cell["type"] == CellType.TEXT:
        value = _quote(value)
    elif cell["type"] == CellType.NOT_CALCULATED:
        value = "not calculated"
    marks = _name_marks(cell, formats) if with_marks else []
    return f"{cell['cell']} {value}" + (f" [{', '.join(marks)}]" if marks else "")


def _name_marks(cell: dict, formats: dict[str, str]) -> list[str]:
    marks = []
    if "characters_left_out" in cell:
        marks.append(f"+{cell['characters_left_out']} characters")
    if "hidden" in cell:
        marks.append("hidden")
    if "invisible" in cell:
        marks.append("invisible")
    if "bold" in cell:
        marks.append("bold")
    if "indent" in cell:
        marks.append(f"indent {cell['indent']}")
    if "number_format" in cell:
        marks.append(formats[cell["number_format"]])
    return marks


def _count_cells(count: int) -> str:
    return "1 cell" if count == 1 else f"{count:,} cells"


def _listed(items: dict) -> str:
    more = f" and {items['left_out']:,} more" if items["left_out"] else ""
    return ", ".join(items["shown"]) + more


def _quote(text: str) -> str:
    """Quote a text and escape its line breaks, so it stays in one line."""
    return json.dumps(text, ensure_ascii=False)
