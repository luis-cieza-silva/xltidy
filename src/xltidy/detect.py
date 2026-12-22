"""Find out what a file really is by looking at its content, not its name."""

import codecs
import io
import re
import zipfile
from enum import StrEnum
from pathlib import Path
from xml.etree import ElementTree

from xlrd.compdoc import CompDoc


class FileType(StrEnum):
    XLSX = ".xlsx"
    XLS = ".xls"
    XLSM = ".xlsm"
    XLSB = ".xlsb"
    ODS = ".ods"
    # An Office file that cannot be opened without its password. The type is hidden too.
    ENCRYPTED = "encrypted"
    HTML = "HTML"
    XML = "XML"
    TEXT = "text"
    UNKNOWN = "unknown"


# Extensions that promise a type.
_EXPECTED_TYPES = {
    ".xlsx": FileType.XLSX,
    ".xls": FileType.XLS,
    ".xlsm": FileType.XLSM,
    ".xlsb": FileType.XLSB,
    ".ods": FileType.ODS,
    ".htm": FileType.HTML,
    ".html": FileType.HTML,
    ".xml": FileType.XML,
    ".csv": FileType.TEXT,
    ".tsv": FileType.TEXT,
    ".txt": FileType.TEXT,
}

_ZIP_SIGNATURE = b"PK\x03\x04"
_OLE2_SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"

# The main part of a workbook has one of these types, in lowercase.
_CONTENT_TYPES = {
    "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml": (
        FileType.XLSX
    ),
    "application/vnd.ms-excel.sheet.macroenabled.main+xml": FileType.XLSM,
    "application/vnd.ms-excel.sheet.binary.macroenabled.main": FileType.XLSB,
}
_ODS_MIME_TYPE = b"application/vnd.oasis.opendocument.spreadsheet"
# Real files need a few KB. The limit stops a small ZIP that expands to gigabytes.
_MAX_CONTENT_TYPES_SIZE = 5_000_000

# The start of a text file is enough to tell what it is.
_TEXT_SAMPLE_SIZE = 65_536
_BINARY_CHARACTERS = re.compile(r"[\x00-\x08\x0e-\x1f]")
# What can come before the first tag: comments, declarations and a doctype.
_MARKUP_PREFIX = re.compile(r"\s*(?:<!--.*?-->|<\?.*?\?>|<!doctype[^>]*>)", re.I | re.S)
_FIRST_TAG = re.compile(r"\s*<([a-z_][\w.:-]*)[\s/>]", re.I)
_HTML_TAGS = {
    *("html", "head", "body", "meta", "title", "style", "script", "link", "base"),
    *("table", "thead", "tbody", "tr", "td", "th", "div", "span", "p", "br"),
    *("center", "font", "form", "h1", "h2", "h3", "b", "a", "img", "ul", "ol"),
}


def detect_file_type(path: Path) -> FileType:
    """Return the type of a file, or `UNKNOWN` if it is not one we recognize."""
    with path.open("rb") as file:
        start = file.read(_TEXT_SAMPLE_SIZE)

    if start.startswith(_ZIP_SIGNATURE):
        return _detect_zip_type(path)
    if start.startswith(_OLE2_SIGNATURE):
        return _detect_ole2_type(path)
    return _detect_text_type(start)


def extension_disagrees(path: Path, file_type: FileType) -> bool:
    """Tell whether the extension promises something other than the real type."""
    extension = path.suffix.lower()
    return extension in _EXPECTED_TYPES and _EXPECTED_TYPES[extension] != file_type


def _detect_zip_type(path: Path) -> FileType:
    """Look inside the ZIP for the part that says what the file is."""
    try:
        with zipfile.ZipFile(path) as archive:
            if "mimetype" in archive.namelist():
                with archive.open("mimetype") as part:
                    mime_type = part.read(2 * len(_ODS_MIME_TYPE))
                if mime_type.strip() == _ODS_MIME_TYPE:
                    return FileType.ODS
            with archive.open("[Content_Types].xml") as part:
                content = part.read(_MAX_CONTENT_TYPES_SIZE + 1)
        if len(content) > _MAX_CONTENT_TYPES_SIZE:
            return FileType.UNKNOWN
        content_types = ElementTree.fromstring(content)
    except Exception:
        # A damaged ZIP can fail in many ways, and all mean the same here.
        return FileType.UNKNOWN
    for element in content_types:
        file_type = _CONTENT_TYPES.get(element.get("ContentType", "").lower())
        if file_type:
            return file_type
    return FileType.UNKNOWN


def _detect_ole2_type(path: Path) -> FileType:
    """Look inside the OLE2 container for a workbook.

    Old Word documents use the same container. So do .xlsx files with a password, but
    an .xls with a password looks like any other until it is read.
    """
    try:
        container = CompDoc(path.read_bytes(), logfile=io.StringIO())
        if container.locate_named_stream("EncryptedPackage")[0] is not None:
            return FileType.ENCRYPTED
        # "Workbook" since Excel 97, "Book" in Excel 5 and 95.
        for name in ("Workbook", "Book"):
            if container.locate_named_stream(name)[0] is not None:
                return FileType.XLS
    except Exception:
        # A damaged container can fail in many ways, and all mean the same here.
        pass
    return FileType.UNKNOWN


def _detect_text_type(start: bytes) -> FileType:
    text = _decode(start)
    if text is None or not text.strip() or _BINARY_CHARACTERS.search(text):
        return FileType.UNKNOWN

    is_xml = text.lstrip().lower().startswith("<?xml")
    position = 0
    while prefix := _MARKUP_PREFIX.match(text, position):
        position = prefix.end()
    tag = _FIRST_TAG.match(text, position)

    if tag and tag[1].lower() in _HTML_TAGS:
        return FileType.HTML
    if tag or is_xml:
        return FileType.XML
    return FileType.TEXT


def _decode(start: bytes) -> str | None:
    """Decode the start of a text file, or return None if it is not text."""
    if start.startswith((b"\xff\xfe", b"\xfe\xff")):
        encodings = ["utf-16"]
    else:
        # Windows-1252 is common in files exported by older systems.
        encodings = ["utf-8-sig", "cp1252"]
    for encoding in encodings:
        try:
            # Not final: the sample can end in the middle of a character.
            return codecs.getincrementaldecoder(encoding)().decode(start)
        except UnicodeDecodeError:
            continue
    return None
