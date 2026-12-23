"""Read .xlsx files."""

import re
import warnings
from collections.abc import Iterator
from contextlib import closing
from dataclasses import replace
from functools import cache
from pathlib import Path
from typing import BinaryIO
from xml.etree import ElementTree

from openpyxl.chartsheet import Chartsheet
from openpyxl.reader.excel import ExcelReader
from openpyxl.styles.numbers import BUILTIN_FORMATS, BUILTIN_FORMATS_MAX_SIZE
from openpyxl.utils import range_boundaries
from openpyxl.worksheet._reader import WorkSheetParser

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
    CellValue,
    Range,
    ReadError,
    Sheet,
    Visibility,
)
from xltidy.colors import XlsxColors
from xltidy.detect import FileType

_VISIBILITY = {
    "visible": Visibility.VISIBLE,
    "hidden": Visibility.HIDDEN,
    "veryHidden": Visibility.VERY_HIDDEN,
}
# openpyxl replaces these dates with an error and only says so in a warning.
_IMPOSSIBLE_DATE = re.compile(
    r"Cell (?P<cell>[A-Z]+\d+) is marked as a date but the serial value (?P<number>\S+)"
)
_MAX_ROWS = 1_048_576
_MAX_COLUMNS = 16_384
# The name of a sheet has quotes if it has spaces or symbols, and two for each one.
_PRINT_AREA = re.compile(
    r"(?:'(?:[^']|'')+'|[^\s',!()]+)!"
    r"(?P<cells>\$?[A-Z]{1,3}\$?\d+(?::\$?[A-Z]{1,3}\$?\d+)?"
    r"|\$?[A-Z]{1,3}:\$?[A-Z]{1,3}|\$?\d+:\$?\d+)"
)
_PRINT_AREAS = re.compile(
    "{0}(?:,{0})*".format(_PRINT_AREA.pattern.replace("?P<cells>", "?:"))
)
# Excel writes control characters as text: a carriage return is "_x000D_". When a text
# really has "_x000D_", its first "_" is written as "_x005F_".
_ESCAPED_CONTROL_CHARACTER = re.compile(r"_x(00[01][0-9A-Fa-f]|005[Ff])_")


def read_xlsx(path: Path) -> Book:
    """Read every sheet and every cell with content."""
    try:
        with path.open("rb") as file:
            return _read(file, path.name)
    except ReadError:
        raise
    except Exception as error:
        # A damaged file can fail anywhere inside openpyxl.
        raise ReadError(f"{path.name} cannot be read: {error}") from error


def _read(file: BinaryIO, name: str) -> Book:
    # openpyxl gives either the saved values or the formulas, so read twice.
    formulas = _find_formulas(file)
    book = Book(name, FileType.XLSX, sheets=[])

    reader = _open(file, saved_values=True)
    with closing(reader.wb) as workbook:
        declared = [sheet.name for sheet in reader.parser.sheets]
        lost = [name for name in declared if name not in workbook.sheetnames]
        if lost:
            raise ReadError(f"{name} is damaged: missing sheets {', '.join(lost)}")

        print_areas = _read_print_areas(reader)
        for position, sheet_name in enumerate(workbook.sheetnames, start=1):
            source = workbook[sheet_name]
            sheet = Sheet(
                sheet_name,
                position,
                visibility=_VISIBILITY[source.sheet_state],
                is_chart=isinstance(source, Chartsheet),
            )
            if not sheet.is_chart:
                book.warnings += _read_cells(source, sheet, formulas[sheet_name])
                sheet.print_areas = print_areas.get(position, [])
            book.sheets.append(sheet)

        if _asks_to_recalculate(reader):
            book.warnings += _warn_about_placeholders(book, formulas)
    return book


def _read_print_areas(reader: ExcelReader) -> dict[int, list[Range]]:
    """Return the print areas by the position of their sheet.

    openpyxl does not read whole columns or rows, and does not say so.
    """
    areas = {}
    for index, names in reader.parser.defined_names.by_sheet().items():
        name = names.get("_xlnm.Print_Area")
        text = (name.value or "") if name else ""
        # A formula, or an area that was deleted, is not a list of ranges.
        if index == "global" or not _PRINT_AREAS.fullmatch(text):
            continue
        areas[index + 1] = [
            _parse_area(match["cells"]) for match in _PRINT_AREA.finditer(text)
        ]
    return areas


def _parse_area(text: str) -> Range:
    """Read a range such as $A$1:$F$40, or whole columns or rows, such as $A:$C."""
    left, top, right, bottom = range_boundaries(text)
    return Range(top or 1, left or 1, bottom or _MAX_ROWS, right or _MAX_COLUMNS)


def _open(file: BinaryIO, *, saved_values: bool) -> ExcelReader:
    """Open the workbook in read-only mode.

    The normal mode silently deletes what is under merged cells.
    """
    file.seek(0)
    reader = ExcelReader(file, read_only=True, data_only=saved_values, keep_links=False)
    with warnings.catch_warnings():
        # About features that do not change the values, such as styles.
        warnings.simplefilter("ignore")
        reader.read()
    return reader


def _find_formulas(file: BinaryIO) -> dict[str, set[tuple[int, int]]]:
    """Return the position of the formulas in each sheet."""
    with closing(_open(file, saved_values=False).wb) as workbook:
        with warnings.catch_warnings():
            # The same warnings appear, and are handled, when reading the values.
            warnings.simplefilter("ignore")
            return {
                source.title: {
                    (cell["row"], cell["column"])
                    for cell in _stored_cells(source)
                    if cell["data_type"] == "f"
                }
                for source in workbook.worksheets
            }


def _stored_cells(source, layout: dict | None = None) -> Iterator[dict]:
    """Return every cell in the XML of a sheet, and fill `layout` at the end.

    This is what openpyxl does inside a read-only sheet. Using the parser directly
    also gives merged ranges and the settings of rows and columns.
    """
    workbook = source.parent
    with source._get_source() as xml:
        parser = WorkSheetParser(
            xml,
            source._shared_strings,
            data_only=workbook.data_only,
            epoch=workbook.epoch,
            date_formats=workbook._date_formats,
            timedelta_formats=workbook._timedelta_formats,
        )
        for _, row in parser.parse():
            yield from row
    if layout is not None:
        layout["merged"] = parser.merged_cells
        layout["rows"] = parser.row_dimensions
        layout["columns"] = parser.column_dimensions
        layout["format"] = getattr(parser, "sheet_format", None)
        layout["views"] = getattr(parser, "views", None)


def _read_cells(
    source, sheet: Sheet, formulas: set[tuple[int, int]]
) -> list[BookWarning]:
    """Fill the sheet and return the warnings about its cells."""
    workbook = source.parent
    colors = XlsxColors(workbook.loaded_theme, workbook._colors)

    @cache
    def read_style(index: int) -> tuple[bool, int, str, bool]:
        style = workbook._cell_styles[index]
        font = workbook._fonts[style.fontId]
        alignment = workbook._alignments[style.alignmentId]
        if style.numFmtId < BUILTIN_FORMATS_MAX_SIZE:
            number_format = BUILTIN_FORMATS.get(style.numFmtId, "General")
        else:
            custom = style.numFmtId - BUILTIN_FORMATS_MAX_SIZE
            number_format = workbook._number_formats[custom]
        return (
            bool(font.b),
            int(alignment.indent or 0),
            number_format,
            colors.hides_text(font, workbook._fills[style.fillId]),
        )

    layout = {}
    not_calculated = []
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        for stored in _stored_cells(source, layout):
            position = (stored["row"], stored["column"])
            content = _convert(stored, is_formula=position in formulas)
            if content is None:
                continue
            cell = Cell(*position, *content, *read_style(stored["style_id"]))
            sheet.cells[position] = cell
            if cell.type is CellType.NOT_CALCULATED:
                not_calculated.append(cell.coordinate)

    return [
        *cell_warnings(
            sheet,
            not_calculated,
            "These formulas have no saved value. Open the file in Excel and save it.",
        ),
        *impossible_dates_warnings(sheet, _restore_impossible_dates(sheet, caught)),
        *scaled_numbers_warnings(sheet),
        *_read_layout(layout, sheet),
    ]


def _convert(stored: dict, *, is_formula: bool) -> tuple[CellValue, CellType] | None:
    """Return the value and type of a cell, or None if it has no content."""
    value: CellValue = stored["value"]
    if value is None or value == "":
        # Type "str" means that the formula was calculated and gave empty text.
        if is_formula and stored["data_type"] != "str":
            return None, CellType.NOT_CALCULATED
        return None

    if stored["data_type"] == "e":
        cell_type = CellType.ERROR
    elif isinstance(value, str):
        cell_type = CellType.TEXT
        value = _ESCAPED_CONTROL_CHARACTER.sub(lambda m: chr(int(m[1], 16)), value)
    elif isinstance(value, bool):
        cell_type = CellType.BOOLEAN
    elif isinstance(value, int | float):
        cell_type = CellType.NUMBER
        value = simplify_number(value)
    else:
        cell_type = CellType.DATE
    return value, cell_type


def _read_layout(layout: dict, sheet: Sheet) -> list[BookWarning]:
    merged = []
    for block in layout["merged"].mergeCell if layout["merged"] else ():
        first_column, first_row, last_column, last_row = range_boundaries(block.ref)
        merged.append(Range(first_row, first_column, last_row, last_column))

    rows = {int(number): row for number, row in layout["rows"].items()}
    default = layout["format"]
    rows_hidden_by_default = bool(default and default.zeroHeight)

    def is_row_hidden(number: int) -> bool:
        if number not in rows:
            return rows_hidden_by_default
        row = rows[number]
        return _is_on(row.get("hidden")) or float(row.get("ht", 1)) == 0

    # A group such as D:F is saved once, with its first and last column.
    hidden_groups = [
        range(int(group["min"]), int(group["max"]) + 1)
        for group in layout["columns"].values()
        if _is_on(group.get("hidden")) or float(group.get("width", 1)) == 0
    ]
    return add_layout(
        sheet,
        merged=merged,
        is_row_hidden=is_row_hidden,
        is_column_hidden=lambda column: any(column in g for g in hidden_groups),
        row_heights={n: float(row["ht"]) for n, row in rows.items() if "ht" in row},
        # The file only says it when it is off.
        hides_zeros=any(
            view.showZeros is False
            for view in (layout["views"].sheetView if layout["views"] else ())
        ),
    )


def _is_on(value: str | None) -> bool:
    return value in ("1", "true")


def _restore_impossible_dates(sheet: Sheet, caught: list) -> list[str]:
    """Put back the numbers that openpyxl replaced with an error."""
    numbers = {}
    for warning in caught:
        if match := _IMPOSSIBLE_DATE.match(str(warning.message)):
            numbers[match["cell"]] = float(match["number"])
    if numbers:
        for position, cell in sheet.cells.items():
            if cell.coordinate in numbers:
                number = simplify_number(numbers[cell.coordinate])
                sheet.cells[position] = replace(
                    cell, value=number, type=CellType.NUMBER
                )
    return list(numbers)


def _asks_to_recalculate(reader: ExcelReader) -> bool:
    """Tell whether the program that wrote the file left the formulas uncalculated.

    Read from the XML, because openpyxl says yes when the file does not say.
    """
    xml = reader.archive.read(reader.parser.workbook_part_name)
    calculation = ElementTree.fromstring(xml).find("{*}calcPr")
    return calculation is not None and _is_on(calculation.get("fullCalcOnLoad"))


def _warn_about_placeholders(book: Book, formulas: dict[str, set]) -> list[BookWarning]:
    """Warn when the saved results of formulas may be placeholders, such as 0."""
    found = []
    for sheet in book.sheets:
        saved = [
            sheet.cells[position].coordinate
            for position in sorted(formulas.get(sheet.name, ()))
            if position in sheet.cells
            and sheet.cells[position].type is not CellType.NOT_CALCULATED
        ]
        found += cell_warnings(
            sheet,
            saved,
            "The file asks to be recalculated when opened, so the results of these "
            "formulas may be wrong. Open the file in Excel and save it.",
        )
    return found
