"""Read .xls files, the format Excel used until 2003."""

import io
import struct
from collections.abc import Iterator
from functools import cache
from pathlib import Path

import xlrd
from openpyxl.styles.numbers import is_date_format, is_timedelta_format
from openpyxl.utils.datetime import CALENDAR_MAC_1904, CALENDAR_WINDOWS_1900, from_excel
from xlrd.biffh import unpack_string, unpack_unicode
from xlrd.compdoc import CompDoc

from xltidy._shared import (
    impossible_dates_warning,
    list_examples,
    simplify_number,
)
from xltidy.book import Book, Cell, CellType, ReadError, Sheet, Visibility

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


def read_xls(path: Path) -> Book:
    """Read every sheet and every cell with content."""
    try:
        return _read(path.read_bytes(), path.name)
    except Exception as error:
        # A damaged file can fail anywhere inside xlrd.
        raise ReadError(f"{path.name} cannot be read: {error}") from error


def _read(content: bytes, name: str) -> Book:
    # Without formatting_info, xlrd does not say which numbers are durations.
    workbook = xlrd.open_workbook(
        file_contents=content,
        formatting_info=True,
        ragged_rows=True,
        logfile=io.StringIO(),
    )
    book = Book(name, sheets=[])
    worksheets = iter(workbook.sheets())
    for position, (sheet_name, visibility, kind) in enumerate(
        _list_sheets(content, workbook), start=1
    ):
        sheet = Sheet(
            sheet_name, position, _VISIBILITY[visibility], is_chart=kind == _CHART
        )
        if kind == _WORKSHEET:
            book.warnings += _read_cells(workbook, next(worksheets), sheet)
        elif not sheet.is_chart:
            book.warnings.append(
                f"Sheet {sheet_name!r} holds macros, and its content was not read."
            )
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
) -> list[str]:
    """Fill the sheet and return the warnings about its cells."""
    epoch = CALENDAR_MAC_1904 if workbook.datemode else CALENDAR_WINDOWS_1900

    @cache
    def number_format(style: int) -> str:
        return workbook.format_map[workbook.xf_list[style].format_key].format_str

    empty_texts = []
    impossible_dates = []
    for row in range(source.nrows):
        for column, stored in enumerate(source.row(row)):
            position = (row + 1, column + 1)
            value = stored.value
            if stored.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
                continue
            if stored.ctype == xlrd.XL_CELL_TEXT:
                cell = Cell(*position, value, CellType.TEXT)
                if value == "":
                    empty_texts.append(cell.coordinate)
                    continue
            elif stored.ctype == xlrd.XL_CELL_BOOLEAN:
                cell = Cell(*position, bool(value), CellType.BOOLEAN)
            elif stored.ctype == xlrd.XL_CELL_ERROR:
                error = xlrd.error_text_from_code[value]
                cell = Cell(*position, error, CellType.ERROR)
            else:
                cell = Cell(*position, simplify_number(value), CellType.NUMBER)
                style = number_format(stored.xf_index)
                if is_date_format(style):
                    try:
                        # The same conversion that openpyxl uses for .xlsx.
                        date = from_excel(
                            value, epoch, timedelta=is_timedelta_format(style)
                        )
                        cell = Cell(*position, date, CellType.DATE)
                    except (OverflowError, ValueError):
                        impossible_dates.append(cell.coordinate)
            sheet.cells[position] = cell

    messages = []
    if empty_texts:
        messages.append(
            f"Sheet {sheet.name!r}: {len(empty_texts)} cells hold empty text "
            f"({list_examples(empty_texts)}). They may be formulas that were never "
            "calculated. Open the file in Excel to check."
        )
    if impossible_dates:
        messages.append(impossible_dates_warning(sheet.name, impossible_dates))
    return messages
