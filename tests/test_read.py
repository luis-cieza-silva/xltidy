"""Workbooks that cannot be read: the message says why, and what to do."""

import io
import struct
import zipfile

import pytest
import xlsxwriter
import xlwt
from typer.testing import CliRunner
from xlwt.CompoundDoc import XlsDoc

from xltidy.book import EncryptedError, ReadError
from xltidy.cli import app
from xltidy.read import read_book


def make_ole2(stream: str, content: bytes) -> bytes:
    """Return an OLE2 container with one stream."""
    file = io.BytesIO()
    XlsDoc().save(file, content)
    # The writer always uses the same name. A name takes 64 bytes, then its size.
    old = "Workbook".encode("utf-16-le").ljust(64, b"\0") + struct.pack("<H", 18)
    size = 2 * len(stream) + 2
    new = stream.encode("utf-16-le").ljust(64, b"\0") + struct.pack("<H", size)
    assert file.getvalue().count(old) == 1
    return file.getvalue().replace(old, new)


def make_encrypted_xlsx() -> bytes:
    return make_ole2("EncryptedPackage", b"\x5a" * 5000)


def make_encrypted_xls() -> bytes:
    workbook = xlwt.Workbook()
    workbook.add_sheet("Sheet1").write(0, 0, "Region")
    content = workbook.get_biff_data()
    # The record that says how the file is encrypted goes after the first one.
    end = 4 + struct.unpack_from("<H", content, 2)[0]
    encryption = struct.pack("<HHHHH", 0x002F, 6, 0, 0x1234, 0x5678)
    return make_ole2("Workbook", content[:end] + encryption + content[end:])


@pytest.mark.parametrize("make", [make_encrypted_xlsx, make_encrypted_xls])
@pytest.mark.parametrize("name", ["report.xlsx", "report.xls"])
def test_a_password(tmp_path, make, name):
    path = tmp_path / name
    path.write_bytes(make())

    with pytest.raises(EncryptedError, match=f"^{name} is encrypted"):
        read_book(path)

    result = CliRunner().invoke(app, ["inspect", str(path)])
    assert result.exit_code == 1
    assert result.stdout == ""
    assert "remove the password" in result.stderr


def test_a_protected_sheet_can_be_read(tmp_path):
    """Its password only stops changes in Excel: the content is not encrypted."""
    path = tmp_path / "report.xlsx"
    with xlsxwriter.Workbook(path) as workbook:
        sheet = workbook.add_worksheet()
        sheet.write("A1", "Region")
        sheet.protect("secret")

    assert read_book(path).sheets[0].cells[1, 1].value == "Region"


XLSM = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
XLSB = "application/vnd.ms-excel.sheet.binary.macroEnabled.main"
ODS = "application/vnd.oasis.opendocument.spreadsheet"


@pytest.mark.parametrize(
    ("extension", "part", "content"),
    [
        (".xlsm", "[Content_Types].xml", f'<T><O ContentType="{XLSM}"/></T>'),
        (".xlsb", "[Content_Types].xml", f'<T><O ContentType="{XLSB}"/></T>'),
        (".ods", "mimetype", ODS),
    ],
)
def test_other_workbooks(tmp_path, extension, part, content):
    right, wrong = tmp_path / f"report{extension}", tmp_path / "report.xlsx"
    for path in (right, wrong):
        with zipfile.ZipFile(path, "w") as archive:
            archive.writestr(part, content)

    with pytest.raises(ReadError, match="save a copy as .xlsx") as error:
        read_book(right)
    assert f"is a file of type {extension}. This type" in str(error.value)

    with pytest.raises(ReadError, match="although its extension is .xlsx"):
        read_book(wrong)

    result = CliRunner().invoke(app, ["inspect", str(right)])
    assert result.exit_code == 1
    assert "not supported yet" in result.stderr
