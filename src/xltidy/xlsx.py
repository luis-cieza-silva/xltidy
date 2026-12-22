"""Read .xlsx files."""

import re
import warnings
from collections.abc import Iterator
from contextlib import closing
from pathlib import Path
from typing import BinaryIO
from xml.etree import ElementTree

from openpyxl.chartsheet import Chartsheet
from openpyxl.reader.excel import ExcelReader

from xltidy.book import (
    Book,
    Cell,
    CellType,
    CellValue,
    ReadError,
    Sheet,
    Visibility,
)

_VISIBILITY = {
    "visible": Visibility.VISIBLE,
    "hidden": Visibility.HIDDEN,
    "veryHidden": Visibility.VERY_HIDDEN,
}
# openpyxl replaces these dates with an error and only says so in a warning.
_IMPOSSIBLE_DATE = re.compile(
    r"Cell (?P<cell>[A-Z]+\d+) is marked as a date but the serial value (?P<number>\S+)"
)
# Excel writes control characters as text: a carriage return is "_x000D_".
_ESCAPED_CONTROL_CHARACTER = re.compile(r"_x(00[01][0-9A-Fa-f])_")
_MAX_EXAMPLES = 5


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
    book = Book(name, sheets=[])

    reader = _open(file, saved_values=True)
    with closing(reader.wb) as workbook:
        declared = [sheet.name for sheet in reader.parser.sheets]
        lost = [name for name in declared if name not in workbook.sheetnames]
        if lost:
            raise ReadError(f"{name} is damaged: missing sheets {', '.join(lost)}")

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
            book.sheets.append(sheet)

        if _asks_to_recalculate(reader):
            book.warnings += _warn_about_placeholders(book, formulas)
    return book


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
                    (cell.row, cell.column)
                    for cell in _stored_cells(source)
                    if cell.data_type == "f"
                }
                for source in workbook.worksheets
            }


def _stored_cells(source) -> Iterator:
    # The size saved in the file can be wrong and would cut the sheet short.
    source.reset_dimensions()
    for row in source.iter_rows():
        # Gaps between cells are filled with objects that have no position.
        yield from (cell for cell in row if hasattr(cell, "row"))


def _read_cells(source, sheet: Sheet, formulas: set[tuple[int, int]]) -> list[str]:
    """Fill the sheet and return the warnings about its cells."""
    not_calculated = []
    with warnings.catch_warnings(record=True) as caught:
        warnings.simplefilter("always")
        for stored in _stored_cells(source):
            position = (stored.row, stored.column)
            cell = _convert(stored, is_formula=position in formulas)
            if cell is None:
                continue
            sheet.cells[position] = cell
            if cell.type is CellType.NOT_CALCULATED:
                not_calculated.append(cell.coordinate)

    messages = []
    if not_calculated:
        messages.append(
            f"Sheet {sheet.name!r}: {len(not_calculated)} formulas have no saved "
            f"value ({_examples(not_calculated)}). Open the file in Excel and save it."
        )
    impossible = _restore_impossible_dates(sheet, caught)
    if impossible:
        messages.append(
            f"Sheet {sheet.name!r}: {len(impossible)} cells have a date format but "
            f"are not possible dates ({_examples(impossible)}). "
            "They are read as numbers."
        )
    return messages


def _convert(stored, *, is_formula: bool) -> Cell | None:
    """Turn an openpyxl cell into ours, or return None if it has no content."""
    value: CellValue = stored.value
    if value is None or value == "":
        # Type "str" means that the formula was calculated and gave empty text.
        if is_formula and stored.data_type != "str":
            return Cell(stored.row, stored.column, None, CellType.NOT_CALCULATED)
        return None

    if stored.data_type == "e":
        cell_type = CellType.ERROR
    elif isinstance(value, str):
        cell_type = CellType.TEXT
        value = _ESCAPED_CONTROL_CHARACTER.sub(lambda m: chr(int(m[1], 16)), value)
    elif isinstance(value, bool):
        cell_type = CellType.BOOLEAN
    elif isinstance(value, int | float):
        cell_type = CellType.NUMBER
        value = _simplify(value)
    else:
        cell_type = CellType.DATE
    return Cell(stored.row, stored.column, value, cell_type)


def _simplify(number: int | float) -> int | float:
    """Return 1 instead of 1.0, because each format stores whole numbers its way."""
    is_whole = isinstance(number, float) and number.is_integer()
    return int(number) if is_whole and abs(number) < 2**53 else number


def _restore_impossible_dates(sheet: Sheet, caught: list) -> list[str]:
    """Put back the numbers that openpyxl replaced with an error."""
    numbers = {}
    for warning in caught:
        if match := _IMPOSSIBLE_DATE.match(str(warning.message)):
            numbers[match["cell"]] = float(match["number"])
    if numbers:
        for position, cell in sheet.cells.items():
            if cell.coordinate in numbers:
                number = _simplify(numbers[cell.coordinate])
                sheet.cells[position] = Cell(*position, number, CellType.NUMBER)
    return list(numbers)


def _asks_to_recalculate(reader: ExcelReader) -> bool:
    """Tell whether the program that wrote the file left the formulas uncalculated.

    Read from the XML, because openpyxl says yes when the file does not say.
    """
    xml = reader.archive.read(reader.parser.workbook_part_name)
    calculation = ElementTree.fromstring(xml).find("{*}calcPr")
    return calculation is not None and calculation.get("fullCalcOnLoad") in (
        "1",
        "true",
    )


def _warn_about_placeholders(book: Book, formulas: dict[str, set]) -> list[str]:
    """Warn when the saved results of formulas may be placeholders, such as 0."""
    saved = sum(
        sheet.cells[position].type is not CellType.NOT_CALCULATED
        for sheet in book.sheets
        for position in formulas.get(sheet.name, ())
        if position in sheet.cells
    )
    if not saved:
        return []
    return [
        f"The file asks to be recalculated when opened, so the values of {saved} "
        "formulas may be wrong. Open the file in Excel and save it."
    ]


def _examples(coordinates: list[str]) -> str:
    shown = ", ".join(coordinates[:_MAX_EXAMPLES])
    return f"{shown}, ..." if len(coordinates) > _MAX_EXAMPLES else shown
