"""Read a workbook, whatever its format."""

from pathlib import Path

from driftmend.book import (
    Book,
    BookWarning,
    EncryptedError,
    ReadError,
    WarningKind,
)
from driftmend.detect import FileType, detect_file_type, extension_disagrees
from driftmend.fillers import filler_warnings
from driftmend.xls import read_xls
from driftmend.xlsx import read_xlsx

_READERS = {FileType.XLSX: read_xlsx, FileType.XLS: read_xls}

_SAVE_AS_XLSX = {
    FileType.XLSM: "Open it in Excel and save a copy as .xlsx. Macros are not copied.",
    FileType.XLSB: "Open it in Excel and save a copy as .xlsx.",
    FileType.ODS: "Open it in LibreOffice or Excel and save a copy as .xlsx.",
}


def read_book(path: Path) -> Book:
    file_type = detect_file_type(path)
    if file_type is FileType.UNKNOWN:
        raise ReadError(
            f"{path.name} is not a file type driftmend recognizes. "
            "It may be empty, damaged or in another format."
        )
    if file_type is FileType.ENCRYPTED:
        raise EncryptedError(path.name)
    is_misnamed = extension_disagrees(path, file_type)
    if file_type not in _READERS:
        but = f", although its extension is {path.suffix}" if is_misnamed else ""
        advice = f" {_SAVE_AS_XLSX[file_type]}" if file_type in _SAVE_AS_XLSX else ""
        raise ReadError(
            f"{path.name} is a file of type {file_type}{but}. "
            f"This type is not supported yet.{advice}"
        )

    book = _READERS[file_type](path)
    if is_misnamed:
        message = f"The extension is {path.suffix}, but the content is {file_type}."
        book.warnings.insert(0, BookWarning(message, kind=WarningKind.EXTENSION))
    book.warnings += filler_warnings(book)
    return book
