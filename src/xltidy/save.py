"""Save tables that passed the checks, without changing or cutting any value."""

import csv
import os
import re
from collections.abc import Callable, Iterable
from contextlib import suppress
from datetime import date, datetime, time, timedelta
from enum import StrEnum
from importlib.metadata import version
from pathlib import Path
from tempfile import TemporaryDirectory

from openpyxl import Workbook
from openpyxl.cell import Cell, WriteOnlyCell
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter

from xltidy.book import CellValue
from xltidy.report import Report
from xltidy.result import Result, Table

PROJECT_URL = "https://github.com/luis-cieza-silva/xltidy"
SUMMARY_NAME = "Generated with xltidy"

_MAX_ROWS = 1_048_576
_MAX_COLUMNS = 16_384
_MAX_TEXT = 32_767
_MAX_SHEET_NAME = 31
_FIRST_DATE = date(1900, 1, 1)
_MAX_DISCARDS = 1_000

# Excel writes these characters as "_x000D_", and so must a text that looks like that.
_ESCAPED = re.compile(r"[\x00-\x08\x0b-\x1f]|_(?=x[0-9A-Fa-f]{4}_)")
# No file can hold these.
_IMPOSSIBLE = re.compile("[\ud800-\udfff\ufffe\uffff]")
_BAD_IN_SHEET_NAME = re.compile(r"[\[\]:*?/\\\x00-\x1f]|^'|'$")
# The name comes from the recipe: a slash could lead to another folder.
_BAD_IN_FILE_NAME = re.compile(r'[<>:"/\\|?*\x00-\x1f]')

_WIDTH_SAMPLE = 100
_MIN_WIDTH, _MAX_WIDTH = 10, 50


class SaveError(Exception):
    """The tables cannot be saved. The message is meant for the user."""


class Format(StrEnum):
    XLSX = "xlsx"
    CSV = "csv"


def find_targets(workbook: Path, format: Format, tables: Iterable[Table]) -> list[Path]:
    """Return the files to create, next to the original."""
    if format is Format.XLSX:
        return [workbook.with_name(f"{workbook.stem}_tidy.xlsx")]
    targets = []
    for table in tables:
        if _BAD_IN_FILE_NAME.search(table.name) or _IMPOSSIBLE.search(table.name):
            raise SaveError(
                f"The table {table.name!r} cannot be the name of a file. "
                "Change its name in the recipe."
            )
        targets.append(workbook.with_name(f"{workbook.stem}_{table.name}.csv"))
    return targets


def refuse_existing(targets: Iterable[Path]) -> None:
    for target in targets:
        if target.exists():
            raise SaveError(f"{target} already exists. Use --overwrite to replace it.")


def save(
    workbook: Path,
    result: Result,
    report: Report,
    *,
    format: Format = Format.XLSX,
    with_summary: bool = True,
    overwrite: bool = False,
) -> list[Path]:
    """Save the tables next to the original file and return the new files.

    Nothing is left half written: the files get their name once they are complete.
    """
    if not report.passed:
        raise SaveError("The tables did not pass the checks.")
    targets = find_targets(workbook, format, result.tables)

    def write(folder: Path) -> None:
        if format is Format.CSV:
            for table, target in zip(result.tables, targets, strict=True):
                _write_csv(folder / target.name, table)
        else:
            summary = _summarize(workbook.name, result, report) if with_summary else []
            _write_xlsx(folder / targets[0].name, result.tables, summary)

    _publish(targets, write, overwrite=overwrite)
    return targets


def _publish(
    targets: list[Path], write: Callable[[Path], None], *, overwrite: bool
) -> None:
    try:
        with TemporaryDirectory(prefix=".xltidy-", dir=targets[0].parent) as folder:
            write(Path(folder))
            if not overwrite:
                refuse_existing(targets)
            for target in targets:
                os.replace(Path(folder) / target.name, target)
    except OSError as error:
        reason = error.strerror or error
        raise SaveError(f"The tables cannot be saved: {reason}.") from error


# CSV


def _write_csv(path: Path, table: Table) -> None:
    columns = table.columns
    # "x" fails if two names are the same file for this system.
    with path.open("x", encoding="utf-8", newline="") as file:
        writer = csv.writer(file, lineterminator="\n")
        try:
            writer.writerow(columns)
            for row in table.rows:
                writer.writerow([_to_csv(row[column].value) for column in columns])
        except UnicodeEncodeError as error:
            raise SaveError(
                f"Table {table.name!r} has a character that cannot be saved."
            ) from error


def _to_csv(value: CellValue) -> object:
    if isinstance(value, bool):
        return "true" if value else "false"
    if isinstance(value, date | time):
        return value.isoformat()
    if isinstance(value, timedelta):
        return _format_duration(value)
    return value


def _format_duration(value: timedelta) -> str:
    """Return hours, minutes and seconds, such as 27:30:00."""
    seconds, microseconds = divmod(abs(value) // timedelta(microseconds=1), 10**6)
    minutes, seconds = divmod(seconds, 60)
    hours, minutes = divmod(minutes, 60)
    sign = "-" if value < timedelta() else ""
    fraction = f".{microseconds:06d}" if microseconds else ""
    return f"{sign}{hours:02d}:{minutes:02d}:{seconds:02d}{fraction}"


# Excel


def _write_xlsx(path: Path, tables: list[Table], summary: list[list]) -> None:
    for table in tables:
        _check_excel_limits(table)
    book = Workbook(write_only=True)
    book.properties.creator = "xltidy"
    try:
        for table in tables:
            _write_table(book.create_sheet(table.name), table)
        if summary:
            _write_summary(book, summary, {table.name.casefold() for table in tables})
    except SaveError:
        # Otherwise openpyxl prints an error about the sheet left open.
        for sheet in book.worksheets:
            sheet.close()
        raise
    book.save(path)


def _check_excel_limits(table: Table) -> None:
    advice = "Use --format csv."
    if len(table.rows) >= _MAX_ROWS:
        raise SaveError(
            f"Table {table.name!r} has {len(table.rows):,} rows and an Excel sheet "
            f"can have {_MAX_ROWS - 1:,} and a header. {advice}"
        )
    if len(table.columns) > _MAX_COLUMNS:
        raise SaveError(
            f"Table {table.name!r} has {len(table.columns):,} columns and an Excel "
            f"sheet can have {_MAX_COLUMNS:,}. {advice}"
        )
    if problem := find_name_problem(table.name):
        raise SaveError(
            f"The table {table.name!r} cannot be the name of an Excel sheet: "
            f"{problem}. Change its name in the recipe."
        )


def find_name_problem(name: str) -> str | None:
    """Say why a table cannot give its name to an Excel sheet, if it cannot."""
    if (length := _excel_length(name)) > _MAX_SHEET_NAME:
        return f"it has {length:,} characters, and the limit is {_MAX_SHEET_NAME}"
    if _BAD_IN_SHEET_NAME.search(name) or _IMPOSSIBLE.search(name):
        return "it has a character that Excel does not accept, such as []:*?/\\"
    if name.casefold() == "history":
        return "Excel keeps that name for itself"
    return None


def _excel_length(text: str) -> int:
    """Count characters as Excel does: some symbols, such as emojis, count as two."""
    return len(text.encode("utf-16-le", "surrogatepass")) // 2


def _write_table(sheet, table: Table) -> None:
    columns = table.columns
    for number, column in enumerate(columns, start=1):
        sample = (row[column].value for row in table.rows[:_WIDTH_SAMPLE])
        longest = max(len(str(value)) for value in (column, *sample))
        width = min(max(longest + 2, _MIN_WIDTH), _MAX_WIDTH)
        sheet.column_dimensions[get_column_letter(number)].width = width
    sheet.freeze_panes = "A2"

    try:
        sheet.append([_make_cell(sheet, column, bold=True) for column in columns])
        for row in table.rows:
            sheet.append([_make_cell(sheet, row[column].value) for column in columns])
    except SaveError as error:
        raise SaveError(
            f"Table {table.name!r} does not fit in Excel: {error} Use --format csv."
        ) from error


def _make_cell(sheet, value: CellValue, *, bold: bool = False) -> Cell | None:
    if value is None:
        return None
    if isinstance(value, str):
        cell = WriteOnlyCell(sheet)
        # openpyxl would turn "=1+1" into a formula, "#N/A" into an error, and cut
        # long texts. Setting the content directly avoids all three.
        cell._value = _to_excel_text(value)
        cell.data_type = "s"
    elif isinstance(value, int | float) and not isinstance(value, bool):
        cell = WriteOnlyCell(sheet)
        # openpyxl would round to 16 digits, and some numbers need 17.
        cell._value = repr(_check_number(value))
        cell.data_type = "n"
    else:
        if isinstance(value, date):
            day = value.date() if isinstance(value, datetime) else value
            if day < _FIRST_DATE:
                raise SaveError(f"it has the date {day}, and Excel starts in 1900.")
        cell = WriteOnlyCell(sheet, value)
    if bold:
        cell.font = Font(bold=True)
    return cell


def _to_excel_text(text: str) -> str:
    if _excel_length(text) > _MAX_TEXT:
        raise SaveError(
            f"it has a text of {len(text):,} characters, and a cell can have "
            f"{_MAX_TEXT:,}."
        )
    if _IMPOSSIBLE.search(text):
        raise SaveError("it has a character that Excel cannot save.")
    return _ESCAPED.sub(lambda match: f"_x{ord(match[0]):04X}_", text)


def _check_number(number: int | float) -> int | float:
    """Excel saves every number as a float, which cannot hold some long integers."""
    if isinstance(number, int):
        with suppress(OverflowError):
            if int(float(number)) == number:
                return number
        raise SaveError(f"it has the number {number}, with too many digits.")
    return number


# Summary sheet


class _Title(str):
    """A text in bold."""


def _summarize(source: str, result: Result, report: Report) -> list[list]:
    """Return the rows of the summary sheet."""
    rows = [
        [_Title(SUMMARY_NAME)],
        ["Version", version("xltidy")],
        ["Project", PROJECT_URL],
        ["Source file", source],
        ["Date", datetime.now().replace(microsecond=0)],
        [],
        [_Title("Table"), _Title("Rows"), _Title("Columns")],
        *([t.name, len(t.rows), ", ".join(t.columns)] for t in result.tables),
        [],
        [_Title("Check"), _Title("Result")],
        *([name, outcome] for name, outcome in report.checks.items()),
        [],
        [_Title("Warnings"), _Title("Times"), _Title("Examples")],
    ]
    for message, finding in report.warnings.items():
        rows.append([message, finding.count, "\n".join(finding.examples)])
    if not report.warnings:
        rows.append(["None"])

    if result.corrections:
        rows += [[], [_Title("Corrected characters"), _Title("Right ones")]]
        rows += [[c.wrong, c.right] for c in result.corrections]

    rows += [[], [_Title("Discarded content"), _Title("Cells"), _Title("Reason")]]
    for discard in result.discarded[:_MAX_DISCARDS]:
        rows.append([discard.sheet, discard.cells, discard.reason])
    if len(result.discarded) > _MAX_DISCARDS:
        rows.append([f"... {len(result.discarded) - _MAX_DISCARDS:,} more"])
    if not result.discarded:
        rows.append(["None"])
    return rows


def _write_summary(book: Workbook, rows: list[list], used_names: set[str]) -> None:
    name, number = SUMMARY_NAME, 1
    while name.casefold() in used_names:
        number += 1
        name = f"{SUMMARY_NAME} {number}"
    sheet = book.create_sheet(name)
    for letter, width in (("A", 50), ("B", 28), ("C", 80)):
        sheet.column_dimensions[letter].width = width
    for row in rows:
        sheet.append(
            [
                _make_cell(sheet, _shorten(value), bold=isinstance(value, _Title))
                for value in row
            ]
        )


def _shorten(value: CellValue) -> CellValue:
    """Make a text fit. Only for the summary: a table is never cut."""
    if isinstance(value, str):
        text = _IMPOSSIBLE.sub("\ufffd", value)
        return text if len(text) <= 2_000 else f"{text[:2_000]}..."
    return value
