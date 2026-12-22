import zipfile
from pathlib import Path

import pytest

from xltidy.detect import FileType, detect_file_type, extension_disagrees

from .test_read import make_encrypted_xlsx

MAIN = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"
XLSM = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
XLSB = "application/vnd.ms-excel.sheet.binary.macroEnabled.main"
ODS = "application/vnd.oasis.opendocument.spreadsheet"
WORD = (
    "application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"
)


def detect(tmp_path, content: bytes) -> FileType:
    path = tmp_path / "file.xls"
    path.write_bytes(content)
    return detect_file_type(path)


def make_zip(path, parts: dict[str, str]) -> Path:
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, content in parts.items():
            archive.writestr(name, content)
    return path


def content_types(content_type: str) -> dict[str, str]:
    override = f'<Override PartName="/main" ContentType="{content_type}"/>'
    return {"[Content_Types].xml": f"<Types>{override}</Types>"}


def test_xlsx(xlsx_file):
    assert detect_file_type(xlsx_file) is FileType.XLSX


def test_xls(xls_file):
    assert detect_file_type(xls_file) is FileType.XLS


@pytest.mark.parametrize("extension", [".xls", ".xlsx", ".csv", ".dat", ""])
def test_the_name_does_not_change_the_result(xlsx_file, xls_file, extension):
    renamed_xlsx = xlsx_file.rename(xlsx_file.with_name(f"a{extension}"))
    renamed_xls = xls_file.rename(xls_file.with_name(f"b{extension}"))

    assert detect_file_type(renamed_xlsx) is FileType.XLSX
    assert detect_file_type(renamed_xls) is FileType.XLS


@pytest.mark.parametrize(
    "content",
    [
        "<html><body></body></html>",
        "<!DOCTYPE html>\n<html></html>",
        "\n\n  <TABLE border=1><tr><td>1</td></tr></TABLE>",
        "<!-- exported --><table></table>",
        '<?xml version="1.0"?><!DOCTYPE html><html></html>',
        '<html xmlns:x="urn:schemas-microsoft-com:office:excel"></html>',
    ],
)
def test_html(tmp_path, content):
    assert detect(tmp_path, content.encode()) is FileType.HTML


@pytest.mark.parametrize(
    "content",
    [
        '<?xml version="1.0"?><?mso-application progid="Excel.Sheet"?><Workbook/>',
        '\n <?xml version="1.0"?>\n<data></data>',
        "<ss:Workbook></ss:Workbook>",
    ],
)
def test_xml(tmp_path, content):
    assert detect(tmp_path, content.encode()) is FileType.XML


@pytest.mark.parametrize(
    "content", ["Region\tTotal\nLima\t10\n", "a;b;c", "<5 years,10", "Just a note"]
)
def test_text(tmp_path, content):
    assert detect(tmp_path, content.encode()) is FileType.TEXT


@pytest.mark.parametrize("encoding", ["utf-8", "utf-8-sig", "utf-16", "cp1252"])
def test_encodings(tmp_path, encoding):
    assert detect(tmp_path, "Año,Región".encode(encoding)) is FileType.TEXT
    html = "<html>Año</html>".encode(encoding)
    assert detect(tmp_path, html) is FileType.HTML


def test_text_sample_that_ends_inside_a_character(tmp_path):
    content = b"a" * 65_535 + "ñ".encode() + b"\x81"

    # The last byte is not valid text, but it is after the sample.
    assert detect(tmp_path, content) is FileType.TEXT


@pytest.mark.parametrize(
    "content",
    [
        b"",
        b" \n\t ",
        b"\x89PNG\r\n\x1a\n\x00\x00\x00\rIHDR",
        b"PK\x03\x04 cut short",
        b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1 cut short",
        b"\x00\x01\x02\x03",
    ],
)
def test_empty_damaged_and_binary_files_are_unknown(tmp_path, content):
    assert detect(tmp_path, content) is FileType.UNKNOWN


def test_half_downloaded_workbooks_are_unknown(tmp_path, xlsx_file, xls_file):
    for file in (xlsx_file, xls_file):
        content = file.read_bytes()
        assert detect(tmp_path, content[: len(content) // 2]) is FileType.UNKNOWN


@pytest.mark.parametrize(
    "parts",
    [
        content_types(WORD),
        {"mimetype": "application/vnd.oasis.opendocument.text"},
        {"mimetype": f"{ODS} and more"},
        {"notes.txt": "hello"},
        {"[Content_Types].xml": "<not valid"},
        {"[Content_Types].xml": " " * 6_000_000},
    ],
    ids=["docx", "odt", "long", "zip", "broken", "huge"],
)
def test_other_zip_files_are_unknown(tmp_path, parts):
    path = make_zip(tmp_path / "file.xlsx", parts)

    assert detect_file_type(path) is FileType.UNKNOWN


@pytest.mark.parametrize(
    ("parts", "expected"),
    [
        (content_types(XLSM), FileType.XLSM),
        (content_types(XLSB), FileType.XLSB),
        ({"mimetype": ODS}, FileType.ODS),
        ({"mimetype": f"{ODS}\n"}, FileType.ODS),
    ],
)
def test_workbooks_that_are_not_read_yet(tmp_path, parts, expected):
    path = make_zip(tmp_path / "file.xlsx", parts)

    assert detect_file_type(path) is expected


def test_xlsx_with_a_password(tmp_path):
    assert detect(tmp_path, make_encrypted_xlsx()) is FileType.ENCRYPTED


def test_the_made_up_zip_helper_can_look_like_an_xlsx(tmp_path):
    path = make_zip(tmp_path / "file.zip", content_types(MAIN))

    assert detect_file_type(path) is FileType.XLSX


def test_ole2_container_without_a_workbook_is_unknown(tmp_path, xls_file):
    content = xls_file.read_bytes()
    name = "Workbook".encode("utf-16-le")
    assert name in content

    renamed = content.replace(name, "Document".encode("utf-16-le"))

    assert detect(tmp_path, renamed) is FileType.UNKNOWN


@pytest.mark.parametrize(
    ("name", "file_type", "expected"),
    [
        ("a.xls", FileType.XLS, False),
        ("a.XLSX", FileType.XLSX, False),
        ("a.xls", FileType.HTML, True),
        ("a.xlsm", FileType.XLSX, True),
        ("a.xlsm", FileType.XLSM, False),
        ("a.ods", FileType.ODS, False),
        ("a.csv", FileType.XLSX, True),
        ("a.dat", FileType.XLSX, False),
        ("a", FileType.XLSX, False),
    ],
)
def test_extension_disagrees(name, file_type, expected):
    assert extension_disagrees(Path(name), file_type) is expected
