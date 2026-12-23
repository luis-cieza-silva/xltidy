"""Read .xls files, the format Excel used until 2003."""

import io
import struct
from collections.abc import Iterator
from functools import cache
from pathlib import Path

import xlrd
from openpyxl.styles.numbers import (
    BUILTIN_FORMATS,
    is_date_format,
    is_timedelta_format,
)
from openpyxl.utils.datetime import CALENDAR_MAC_1904, CALENDAR_WINDOWS_1900, from_excel
from xlrd.biffh import unpack_string, unpack_unicode
from xlrd.compdoc import CompDoc

from xltidy._shared import (
    add_layout,
    cell_warnings,
    impossible_dates_warnings,
    scaled_numbers_warnings,
    simplify_number,
)
from xltidy.book import (
    Book,
    BookWarning,
    Cell,
    CellType,
    EncryptedError,
    Range,
    ReadError,
    Sheet,
    Visibility,
)
from xltidy.colors import xls_hides_text
from xltidy.detect import FileType

_VISIBILITY = {
    0: Visibility.VISIBLE,
    1: Visibility.HIDDEN,
    2: Visibility.VERY_HIDDEN,
}

# The file is a list of records: a type, a size and the data.
_RECORD_HEADER = struct.Struct("<HH")
_SHEET_RECORD = 0x0085
_END_RECORD = 0x000A
_WORKSHEET = 0
_CHART = 2
_FIRST_UNICODE_VERSION = 80

_TWIPS_PER_POINT = 20


def read_xls(path: Path) -> Book:
    """Read every sheet and every cell with content."""
    try:
        return _read(path.read_bytes(), path.name)
    except Exception as error:
        # xlrd has no error of its own for this.
        if isinstance(error, xlrd.XLRDError) and "encrypted" in str(error):
            raise EncryptedError(path.name) from error
        # A damaged file can fail anywhere inside xlrd.
        raise ReadError(f"{path.name} cannot be read: {error}") from error


def _read(content: bytes, name: str) -> Book:
    # Without formatting_info, xlrd gives no formatting and hides which numbers are
    # durations.
    workbook = xlrd.open_workbook(
        file_contents=content,
        formatting_info=True,
        ragged_rows=True,
        logfile=io.StringIO(),
    )
    book = Book(name, FileType.XLS, sheets=[])
    worksheets = iter(workbook.sheets())
    for position, (sheet_name, visibility, kind) in enumerate(
        _list_sheets(content, workbook), start=1
    ):
        sheet = Sheet(
            sheet_name, position, _VISIBILITY[visibility], is_chart=kind == _CHART
        )
        if kind == _WORKSHEET:
            source = next(worksheets)
            book.warnings += _read_cells(workbook, source, sheet)
            book.warnings += scaled_numbers_warnings(sheet)
            book.warnings += _read_layout(source, sheet)
            sheet.print_areas = _read_print_areas(workbook, source)
        elif not sheet.is_chart:
            message = "This sheet holds macros, and its content was not read."
            book.warnings.append(BookWarning(message, sheet_name))
        book.sheets.append(sheet)
    return book


def _list_sheets(content: bytes, workbook: xlrd.Book) -> Iterator[tuple[str, int, int]]:
    """Return the name, visibility and kind of every sheet, in order.

    Read from the file, because xlrd skips chart sheets without saying so.
    """
    container = CompDoc(content, logfile=io.StringIO())
    stream = "Workbook" if workbook.biff_version >= _FIRST_UNICODE_VERSION else "Book"
    data, position, _ = container.locate_named_stream(stream)
    while True:
        record, size = _RECORD_HEADER.unpack_from(data, position)
        position += _RECORD_HEADER.size
        if record == _END_RECORD:
            return
        if record == _SHEET_RECORD:
            sheet = data[position : position + size]
            if workbook.biff_version >= _FIRST_UNICODE_VERSION:
                name = unpack_unicode(sheet, 6, lenlen=1)
            else:
                name = unpack_string(sheet, 6, workbook.encoding, lenlen=1)
            # Only the first two bits hold the visibility.
            yield name, sheet[4] & 0b11, sheet[5]
        position += size


def _read_cells(
    workbook: xlrd.Book, source: xlrd.sheet.Sheet, sheet: Sheet
) -> list[BookWarning]:
    """Fill the sheet and return the warnings about its cells."""
    epoch = CALENDAR_MAC_1904 if workbook.datemode else CALENDAR_WINDOWS_1900

    @cache
    def read_style(index: int) -> tuple[bool, int, str, bool]:
        style = workbook.xf_list[index]
        font = workbook.font_list[style.font_index]
        fill = style.background
        number_format = workbook.format_map[style.format_key].format_str
        return (
            bool(font.bold),
            style.alignment.indent_level,
            # Use the names that .xlsx gives to the formats that come with Excel.
            BUILTIN_FORMATS.get(style.format_key, number_format),
            xls_hides_text(
                font.colour_index,
                fill.fill_pattern,
                fill.pattern_colour_index,
                workbook.colour_map,
            ),
        )

    empty_texts = []
    impossible_dates = []
    for row in range(source.nrows):
        for column, stored in enumerate(source.row(row)):
            position = (row + 1, column + 1)
            value = stored.value
            if stored.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                continue
            style = read_style(stored.xf_index)
            number_format = style[2]
            if stored.ctype == xlrd.XL_CELL_TEXT:
                cell = Cell(*position, value, CellType.TEXT, *style)
                if value == "":
                    empty_texts.append(cell.coordinate)
                    continue
            elif stored.ctype == xlrd.XL_CELL_BOOLEAN:
                cell = Cell(*position, bool(value), CellType.BOOLEAN, *style)
            elif stored.ctype == xlrd.XL_CELL_ERROR:
                error = xlrd.error_text_from_code[value]
                cell = Cell(*position, error, CellType.ERROR, *style)
            else:
                cell = Cell(*position, simplify_number(value), CellType.NUMBER, *style)
                if is_date_format(number_format):
                    try:
                        # The same conversion that openpyxl uses for .xlsx.
                        date = from_excel(
                            value, epoch, timedelta=is_timedelta_format(number_format)
                        )
                        cell = Cell(*position, date, CellType.DATE, *style)
                    except (OverflowError, ValueError):
                        impossible_dates.append(cell.coordinate)
            sheet.cells[position] = cell

    return [
        *cell_warnings(
            sheet,
            empty_texts,
            "These cells hold empty text. They may be formulas that were never "
            "calculated. Open the file in Excel to check.",
        ),
        *impossible_dates_warnings(sheet, impossible_dates),
    ]


def _read_layout(source: xlrd.sheet.Sheet, sheet: Sheet) -> list[BookWarning]:
    # xlrd counts from 0 and leaves out the end of each range.
    merged = [
        Range(first_row + 1, first_column + 1, end_row, end_column)
        for first_row, end_row, first_column, end_column in source.merged_cells
    ]

    def is_row_hidden(row: int) -> bool:
        info = source.rowinfo_map.get(row - 1)
        if info is None:
            return bool(source.default_row_hidden)
        return bool(info.hidden) or info.height == 0

    def is_column_hidden(column: int) -> bool:
        info = source.colinfo_map.get(column - 1)
        return info is not None and (bool(info.hidden) or info.width == 0)

    return add_layout(
        sheet,
        merged=merged,
        is_row_hidden=is_row_hidden,
        is_column_hidden=is_column_hidden,
        row_heights={
            row + 1: info.height / _TWIPS_PER_POINT
            for row, info in source.rowinfo_map.items()
            if info.height is not None
        },
        hides_zeros=not source.show_zero_values,
    )


def _read_print_areas(workbook: xlrd.Book, source: xlrd.sheet.Sheet) -> list[Range]:
    name = workbook.name_and_scope_map.get(("print_area", source.number))
    result = getattr(name, "result", None)
    # A formula, or an area that was deleted, is not a list of ranges.
    if result is None or result.kind != xlrd.formula.oREF or not result.value:
        return []
    areas = []
    for area in result.value:
        first_sheet, end_sheet, first_row, end_row, first_column, end_column = (
            area.coords
        )
        if (first_sheet, end_sheet) != (source.number, source.number + 1):
            return []
        areas.append(Range(first_row + 1, first_column + 1, end_row, end_column))
    return areas
