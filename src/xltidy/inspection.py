"""Describe a workbook in a size that fits in the context of an agent.

Each function returns plain data, ready for JSON. `render` turns the same data into
text, so both outputs always say the same.
"""

import json
import re
from collections.abc import Iterable
from dataclasses import asdict
from datetime import date, datetime, time, timedelta

from openpyxl.utils import get_column_letter, range_boundaries

from xltidy._conversions import is_blank
from xltidy._shared import is_invisible
from xltidy.book import Book, BookWarning, Cell, CellType, Range, Sheet
from xltidy.hidden import HiddenBlock, find_hidden, join_consecutive

DEFAULT_CELL_LIMIT = 500
# About 4,000 tokens.
_MAX_SUMMARY_SIZE = 12_000
# Rows shown from the top and the bottom of each sheet, from more to less detail.
# The bottom is where notes, sources and totals usually are.
_SAMPLE_SIZES = [(10, 3), (6, 2), (4, 1), (2, 0), (0, 0)]
_MAX_SAMPLE_CELLS_PER_ROW = 8
_MAX_SAMPLE_TEXT = 100
_MAX_LISTED = 10
_MAX_LISTED_IN_DETAIL = 100
_MAX_EXAMPLES = 5

# "3", "-1", "sheet3" or "sheet-1".
_SHEET_POSITION = re.compile(r"(?:sheet)?(-?\d+)", re.IGNORECASE)


class RequestError(Exception):
    """The sheet or range asked for does not exist. The message is for the user."""


def summarize(book: Book) -> dict:
    """Describe every sheet, with a sample of its cells."""

    def describe(sheet: Sheet, size: tuple[int, int]) -> dict:
        return _describe(sheet) | _sample(sheet, *size)

    def fits() -> bool:
        return len(render(summary)) <= _MAX_SUMMARY_SIZE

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
            "There are too many sheets to describe here. Use --sheet NAME to see one."
        )
        return summary

    # Use the space left for the first sheets: the others are often similar.
    for index, sheet in enumerate(book.sheets):
        smaller = summary["sheets"][index]
        summary["sheets"][index] = describe(sheet, _SAMPLE_SIZES[0])
        if not fits():
            summary["sheets"][index] = smaller
            break
    return summary


def list_sheets(book: Book) -> dict:
    """Describe only how many sheets there are, and the basics of each one."""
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
            for sheet in book.sheets
        ],
    }


def show_cells(
    book: Book,
    sheet_name: str | None,
    cell_range: str | None,
    limit: int = DEFAULT_CELL_LIMIT,
) -> dict:
    """Describe one sheet, with all the cells in the range up to the limit."""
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
    shown = cells[:limit]
    if len(cells) > limit and shown[0].row != cells[limit].row:
        # Do not cut a row in half, unless it is the only one.
        shown = [cell for cell in shown if cell.row != cells[limit].row]

    result = {
        "file": book.name,
        "type": str(book.file_type),
        "warnings": _group_warnings([*notices, *book.warnings], sheet),
        "sheets": [_describe(sheet, max_listed=_MAX_LISTED_IN_DETAIL)],
        "range": str(block) if block else None,
        "cells": [
            _describe_cell(cell) | ({"hidden": True} if sheet.is_hidden(cell) else {})
            for cell in shown
        ],
    }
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


def render(data: dict) -> str:
    """Turn the data of the functions above into text."""
    if "count" in data:
        return _render_list(data)
    formats = _name_formats(data)
    count = len(data["sheets"])
    lines = [f"{data['file']} ({data['type']})"]
    if "cells" not in data:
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


def _some(items: Iterable[str], limit: int) -> dict:
    items = list(items)
    return {"shown": items[:limit], "left_out": max(0, len(items) - limit)}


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
        hidden = "" if sheet["visibility"] == "visible" else f", {sheet['visibility']}"
        lines.append(
            f"  {sheet['position']}: {_quote(sheet['name'])}, {content}{hidden}"
        )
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
    return lines


def _render_rows(
    cells: list[dict], formats: dict[str, str], left_out: dict[str, int] | None = None
) -> list[str]:
    rows: dict[str, list[str]] = {}
    for cell in cells:
        number = cell["cell"].lstrip("ABCDEFGHIJKLMNOPQRSTUVWXYZ")
        rows.setdefault(number, []).append(_render_cell(cell, formats))
    lines = []
    for number, row in rows.items():
        more = (left_out or {}).get(number)
        lines.append(
            "  " + " | ".join(row) + (f" | +{_count_cells(more)}" if more else "")
        )
    return lines


def _render_cell(cell: dict, formats: dict[str, str]) -> str:
    value = cell["value"]
    if cell["type"] == CellType.TEXT:
        value = _quote(value)
    elif cell["type"] == CellType.NOT_CALCULATED:
        value = "not calculated"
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
    return f"{cell['cell']} {value}" + (f" [{', '.join(marks)}]" if marks else "")


def _count_cells(count: int) -> str:
    return "1 cell" if count == 1 else f"{count:,} cells"


def _listed(items: dict) -> str:
    more = f" and {items['left_out']:,} more" if items["left_out"] else ""
    return ", ".join(items["shown"]) + more


def _quote(text: str) -> str:
    """Quote a text and escape its line breaks, so it stays in one line."""
    return json.dumps(text, ensure_ascii=False)
