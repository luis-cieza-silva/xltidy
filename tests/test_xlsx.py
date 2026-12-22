import re
import zipfile
from datetime import datetime, time, timedelta

import openpyxl
import pytest
import xlsxwriter

from xltidy.book import CellType, Range, ReadError, Visibility
from xltidy.xlsx import read_xlsx


@pytest.fixture
def write(tmp_path):
    """Return a function that builds a workbook and reads it with our reader."""

    def _write(build, **options):
        path = tmp_path / "report.xlsx"
        with xlsxwriter.Workbook(path, options) as workbook:
            build(workbook)
        return read_xlsx(path)

    return _write


def edit_part(path, part, edit):
    """Change one of the files inside the .xlsx."""
    with zipfile.ZipFile(path) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    parts[part] = edit(parts[part].decode()).encode()
    with zipfile.ZipFile(path, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)


def values(sheet):
    return {cell.coordinate: (cell.value, cell.type) for cell in sheet.cells.values()}


def test_values_and_types(write):
    def build(workbook):
        sheet = workbook.add_worksheet("Data")
        sheet.write("A1", "Region")
        sheet.write("B1", 10)
        sheet.write("C1", 2.5)
        sheet.write("D1", True)
        sheet.write_formula("E1", "=1/0", None, "#DIV/0!")
        sheet.write("F1", 3.0)

    book = write(build)

    assert book.name == "report.xlsx"
    assert book.sheets[0].name == "Data"
    assert values(book.sheets[0]) == {
        "A1": ("Region", CellType.TEXT),
        "B1": (10, CellType.NUMBER),
        "C1": (2.5, CellType.NUMBER),
        "D1": (True, CellType.BOOLEAN),
        "E1": ("#DIV/0!", CellType.ERROR),
        "F1": (3, CellType.NUMBER),
    }


@pytest.mark.parametrize(
    "text",
    ["  indented", "two\nlines", "a\r\nb", "-", "...", "1/", "=not a formula", " "],
)
def test_text_is_kept_exactly(write, text):
    book = write(lambda workbook: workbook.add_worksheet().write_string("A1", text))

    assert values(book.sheets[0]) == {"A1": (text, CellType.TEXT)}


@pytest.mark.parametrize("date_1904", [False, True])
def test_dates_in_both_date_systems(write, date_1904):
    def build(workbook):
        sheet = workbook.add_worksheet()
        for row, (value, number_format) in enumerate(
            [
                (datetime(2026, 1, 31), "yyyy-mm-dd"),
                (datetime(2026, 1, 31, 12, 30), "yyyy-mm-dd hh:mm"),
                (time(8, 15), "hh:mm"),
                (timedelta(hours=30), "[h]:mm"),
            ]
        ):
            style = workbook.add_format({"num_format": number_format})
            sheet.write_datetime(row, 0, value, style)

    book = write(build, date_1904=date_1904)

    assert values(book.sheets[0]) == {
        "A1": (datetime(2026, 1, 31), CellType.DATE),
        "A2": (datetime(2026, 1, 31, 12, 30), CellType.DATE),
        "A3": (time(8, 15), CellType.DATE),
        "A4": (timedelta(hours=30), CellType.DATE),
    }


def test_impossible_date_keeps_its_number_and_warns(write):
    def build(workbook):
        style = workbook.add_format({"num_format": "yyyy-mm-dd"})
        workbook.add_worksheet("Data").write_number("B2", 99_999_999, style)

    book = write(build)

    assert values(book.sheets[0]) == {"B2": (99_999_999, CellType.NUMBER)}
    assert len(book.warnings) == 1
    assert book.warnings[0].sheet == "Data"
    assert book.warnings[0].cells == ("B2",)


def test_formula_without_saved_value_is_not_an_empty_cell(tmp_path):
    path = tmp_path / "report.xlsx"
    workbook = openpyxl.Workbook()
    workbook.active.title = "Data"
    for row in range(1, 8):
        workbook.active.cell(row, 1, "=1+1")
    workbook.save(path)

    book = read_xlsx(path)

    assert len(book.sheets[0].cells) == 7
    assert values(book.sheets[0])["A1"] == (None, CellType.NOT_CALCULATED)
    assert len(book.warnings) == 1
    assert "no saved value" in book.warnings[0].message
    assert book.warnings[0].sheet == "Data"
    assert len(book.warnings[0].cells) == 7


def test_warns_when_formulas_may_hold_placeholders(write):
    def build(workbook):
        sheet = workbook.add_worksheet()
        sheet.write_formula("A1", "=1+1")  # XlsxWriter saves 0.

    book = write(build)

    assert values(book.sheets[0]) == {"A1": (0, CellType.NUMBER)}
    assert len(book.warnings) == 1
    assert "recalculated" in book.warnings[0].message


def test_no_warning_without_formulas(write):
    book = write(lambda workbook: workbook.add_worksheet().write("A1", 1))

    assert book.warnings == []


@pytest.mark.parametrize("calculation", ["", '<calcPr calcId="191029"/>'])
def test_calculated_formulas_are_trusted(tmp_path, calculation):
    path = tmp_path / "report.xlsx"
    with xlsxwriter.Workbook(path) as workbook:
        workbook.add_worksheet().write_formula("A1", "=1+1", None, 2)
    edit_part(
        path, "xl/workbook.xml", lambda xml: re.sub("<calcPr.*?/>", calculation, xml)
    )

    book = read_xlsx(path)

    assert values(book.sheets[0]) == {"A1": (2, CellType.NUMBER)}
    assert book.warnings == []


def test_formula_that_gives_empty_text_has_no_content(tmp_path):
    path = tmp_path / "report.xlsx"
    with xlsxwriter.Workbook(path) as workbook:
        workbook.add_worksheet().write_formula("A1", '=""', None, "x")
    # This is how Excel saves an empty result.
    edit_part(
        path,
        "xl/worksheets/sheet1.xml",
        lambda xml: xml.replace("<v>x</v>", "<v></v>"),
    )

    book = read_xlsx(path)

    assert book.sheets[0].cells == {}
    assert book.warnings == []


def test_used_range_ignores_cells_with_only_formatting(write):
    def build(workbook):
        sheet = workbook.add_worksheet()
        sheet.write("B3", "Region")
        sheet.write("D7", 1)
        sheet.write_blank("Z90", None, workbook.add_format({"bold": True}))

    assert write(build).sheets[0].used_range == Range(3, 2, 7, 4)


def test_a_wrong_size_saved_in_the_file_does_not_hide_cells(tmp_path):
    path = tmp_path / "report.xlsx"
    with xlsxwriter.Workbook(path) as workbook:
        sheet = workbook.add_worksheet()
        sheet.write("A1", 1)
        sheet.write("C5", 2)
    edit_part(
        path,
        "xl/worksheets/sheet1.xml",
        lambda xml: re.sub('<dimension ref=".*?"/>', '<dimension ref="A1"/>', xml),
    )

    assert read_xlsx(path).sheets[0].used_range == Range(1, 1, 5, 3)


def test_content_under_merged_cells_is_not_lost(write):
    def build(workbook):
        sheet = workbook.add_worksheet()
        sheet.merge_range("A1:B1", "Title")
        sheet.write("B1", "covered")

    assert values(write(build).sheets[0]) == {
        "A1": ("Title", CellType.TEXT),
        "B1": ("covered", CellType.TEXT),
    }


def test_sheet_order_and_visibility(write):
    def build(workbook):
        workbook.add_worksheet("Shown")
        workbook.add_worksheet("Hidden").hide()
        workbook.add_worksheet("Secret").very_hidden()

    sheets = write(build).sheets

    assert [(s.position, s.name, s.visibility) for s in sheets] == [
        (1, "Shown", Visibility.VISIBLE),
        (2, "Hidden", Visibility.HIDDEN),
        (3, "Secret", Visibility.VERY_HIDDEN),
    ]


def test_chart_sheets_are_listed_without_cells(write):
    def build(workbook):
        workbook.add_worksheet("Data").write("A1", 1)
        chart = workbook.add_chart({"type": "bar"})
        chart.add_series({"values": "=Data!$A$1"})
        workbook.add_chartsheet("Chart").set_chart(chart)

    data, chart = write(build).sheets

    assert not data.is_chart
    assert chart.is_chart
    assert chart.position == 2
    assert chart.used_range is None


def test_empty_workbook(write):
    book = write(lambda workbook: workbook.add_worksheet())

    assert book.sheets[0].cells == {}
    assert book.sheets[0].used_range is None
    assert book.warnings == []


def test_reads_the_file_whatever_its_extension(xlsx_file):
    path = xlsx_file.rename(xlsx_file.with_suffix(".xls"))

    assert values(read_xlsx(path).sheets[0]) == {"A1": ("Region", CellType.TEXT)}


@pytest.mark.parametrize("part", ["xl/worksheets/sheet1.xml", "xl/workbook.xml"])
def test_damaged_file_gives_a_clear_error(xlsx_file, part):
    edit_part(xlsx_file, part, lambda xml: xml[: len(xml) // 2])

    with pytest.raises(ReadError, match=r"report\.xlsx cannot be read"):
        read_xlsx(xlsx_file)


def test_missing_sheet_is_an_error(xlsx_file):
    with zipfile.ZipFile(xlsx_file) as archive:
        parts = {name: archive.read(name) for name in archive.namelist()}
    del parts["xl/worksheets/sheet1.xml"]
    with zipfile.ZipFile(xlsx_file, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)

    with pytest.raises(ReadError, match="Sheet1"):
        read_xlsx(xlsx_file)
