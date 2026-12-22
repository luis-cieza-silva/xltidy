"""Read a workbook, whatever its format."""

from pathlib import Path

from xltidy.book import Book, BookWarning, ReadError
from xltidy.detect import FileType, detect_file_type, extension_disagrees
from xltidy.xls import read_xls
from xltidy.xlsx import read_xlsx

_READERS = {FileType.XLSX: read_xlsx, FileType.XLS: read_xls}


def read_book(path: Path) -> Book:
    """Read a workbook with the reader that fits its content, not its name."""
    file_type = detect_file_type(path)
    if file_type is FileType.UNKNOWN:
        raise ReadError(
            f"{path.name} is not a file type xltidy recognizes. "
            "It may be empty, damaged, password-protected or in another format."
        )
    is_misnamed = extension_disagrees(path, file_type)
    if file_type not in _READERS:
        but = f", although its extension is {path.suffix}" if is_misnamed else ""
        raise ReadError(
            f"{path.name} is a file of type {file_type}{but}. "
            "This type is not supported yet."
        )

    book = _READERS[file_type](path)
    if is_misnamed:
        message = f"The extension is {path.suffix}, but the content is {file_type}."
        book.warnings.insert(0, BookWarning(message))
    return book
