import struct
from datetime import datetime, time, timedelta

import pytest
import xlsxwriter
import xlwt

from xltidy.book import CellType, ReadError, Visibility
from xltidy.xls import read_xls
from xltidy.xlsx import read_xlsx

# How a formula with empty text, or never calculated, is saved.
EMPTY_RESULT = struct.pack("<Q", 0xFFFF000000000003)


@pytest.fixture
def write(tmp_path):
    """Return a function that builds a workbook and reads it with our reader."""

    def _write(build, edit=lambda content: content):
        path = tmp_path / "report.xls"
        workbook = xlwt.Workbook()
        build(workbook)
        workbook.save(path)
        path.write_bytes(edit(path.read_bytes()))
        return read_xls(path)

    return _write


def values(sheet):
    return {cell.coordinate: (cell.value, cell.type) for cell in sheet.cells.values()}


@pytest.mark.parametrize("date_1904", [False, True])
def test_gives_the_same_result_as_xlsx(tmp_path, write, date_1904):
    rows = [
        ("Region", None),
        ("  indented", None),
        ("a\r\nb", None),
        ("Año ñ €", None),
        ("-", None),
        (10, None),
        (2.5, None),
        (-3.0, None),
        (True, None),
        (0.15, "0%"),
        (datetime(2026, 1, 31), "yyyy-mm-dd"),
        (datetime(2026, 1, 31, 12, 30), "yyyy-mm-dd hh:mm"),
        (datetime(2026, 1, 31), "d-mmm-yy"),
        (time(8, 15), "hh:mm"),
        (1.25, "[h]:mm"),
        (99_999_999, "yyyy-mm-dd"),
        (2026, '0"d"'),
    ]

    def build_xls(workbook):
        workbook.dates_1904 = date_1904
        sheet = workbook.add_sheet("Data")
        for row, (value, number_format) in enumerate(rows, start=2):
            style = xlwt.easyxf(num_format_str=number_format or "General")
            sheet.write(row, 1, value, style)
        sheet.row(0).set_cell_error(0, "#DIV/0!")
        sheet.write_merge(1, 1, 0, 3, "Title")
        sheet.write(40, 9, None, xlwt.easyxf("font: bold on"))
        workbook.add_sheet("Hidden").visibility = 1
        workbook.add_sheet("Secret").visibility = 2

    path = tmp_path / "report.xlsx"
    with xlsxwriter.Workbook(path, {"date_1904": date_1904}) as workbook:
        sheet = workbook.add_worksheet("Data")
        for row, (value, number_format) in enumerate(rows, start=2):
            style = workbook.add_format({"num_format": number_format or "General"})
            sheet.write(row, 1, value, style)
        sheet.write_formula(0, 0, "=1/0", None, "#DIV/0!")
        sheet.merge_range(1, 0, 1, 3, "Title")
        sheet.write_blank(40, 9, None, workbook.add_format({"bold": True}))
        workbook.add_worksheet("Hidden").hide()
        workbook.add_worksheet("Secret").very_hidden()

    xls = write(build_xls)
    xlsx = read_xlsx(path)

    assert xls.sheets == xlsx.sheets
    assert values(xls.sheets[0])["B17"] == (timedelta(hours=30), CellType.DATE)
    # XlsxWriter also asks for a recalculation, which .xls cannot say.
    assert xls.warnings == xlsx.warnings[:1]
    assert "not possible dates" in xls.warnings[0].message
    assert xls.warnings[0].cells == ("B18",)


def test_formula_with_saved_result(write):
    def build(workbook):
        workbook.add_sheet("Data").write(0, 0, xlwt.Formula("1+1"))

    book = write(
        build, edit=lambda content: content.replace(EMPTY_RESULT, struct.pack("<d", 2))
    )

    assert values(book.sheets[0]) == {"A1": (2, CellType.NUMBER)}
    assert book.warnings == []


def test_formula_that_may_not_be_calculated_gives_a_warning(write):
    def build(workbook):
        workbook.add_sheet("Data").write(0, 0, xlwt.Formula("1+1"))

    book = write(build)

    assert book.sheets[0].cells == {}
    assert len(book.warnings) == 1
    assert "empty text" in book.warnings[0].message
    assert book.warnings[0].cells == ("A1",)


@pytest.mark.parametrize(
    ("kind", "is_chart", "warnings"), [(2, True, 0), (1, False, 1)]
)
def test_sheets_that_xlrd_skips_are_listed(write, kind, is_chart, warnings):
    def build(workbook):
        for name in ("First", "Special", "Last"):
            workbook.add_sheet(name).write(0, 0, name)

    def change_kind(content):
        # In the list of sheets, the kind goes just before the name.
        name = b"\x07\x00Special"
        assert content.count(b"\x00" + name) == 1
        return content.replace(b"\x00" + name, bytes([kind]) + name)

    book = write(build, edit=change_kind)

    assert [(s.position, s.name, s.is_chart) for s in book.sheets] == [
        (1, "First", False),
        (2, "Special", is_chart),
        (3, "Last", False),
    ]
    assert book.sheets[1].cells == {}
    assert values(book.sheets[2]) == {"A1": ("Last", CellType.TEXT)}
    assert len(book.warnings) == warnings


def test_content_under_merged_cells_is_not_lost(write):
    def build(workbook):
        sheet = workbook.add_sheet("Data", cell_overwrite_ok=True)
        sheet.write_merge(0, 0, 0, 1, "Title")
        sheet.write(0, 1, "covered")

    assert values(write(build).sheets[0]) == {
        "A1": ("Title", CellType.TEXT),
        "B1": ("covered", CellType.TEXT),
    }


def test_empty_workbook(write):
    book = write(lambda workbook: workbook.add_sheet("Empty"))

    assert book.sheets[0].used_range is None
    assert book.sheets[0].visibility is Visibility.VISIBLE
    assert book.warnings == []


def test_damaged_file_gives_a_clear_error(xls_file):
    xls_file.write_bytes(xls_file.read_bytes()[:1000])

    with pytest.raises(ReadError, match=r"report\.xls cannot be read"):
        read_xls(xls_file)
