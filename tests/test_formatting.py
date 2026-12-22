"""Formatting must be the same in both formats, so each test builds both files."""

import re
import zipfile

import pytest
import xlsxwriter
import xlwt

from xltidy._shared import find_divisor
from xltidy.book import Range
from xltidy.inspection import summarize
from xltidy.recipe import RecipeBook
from xltidy.xls import read_xls
from xltidy.xlsx import read_xlsx


@pytest.fixture
def write(tmp_path):
    """Build the same sheet in both formats and return both results.

    `cells` holds (row, column, value, bold, indent), counting from 0.
    """

    def _write(
        cells,
        merged=(),
        hidden_rows=(),
        hidden_columns=(),
        row_heights=(),
    ):
        xlsx_path = tmp_path / "report.xlsx"
        with xlsxwriter.Workbook(xlsx_path) as workbook:
            sheet = workbook.add_worksheet("Data")
            for block in merged:
                sheet.merge_range(*block, "")
            for row, column, value, bold, indent in cells:
                style = workbook.add_format({"bold": bold, "indent": indent})
                sheet.write(row, column, value, style)
            for row in hidden_rows:
                sheet.set_row(row, None, None, {"hidden": True})
            for first, last in hidden_columns:
                sheet.set_column(first, last, None, None, {"hidden": True})
            for row, height in row_heights:
                sheet.set_row(row, height)

        xls_path = tmp_path / "report.xls"
        workbook = xlwt.Workbook()
        sheet = workbook.add_sheet("Data", cell_overwrite_ok=True)
        for first_row, first_column, last_row, last_column in merged:
            sheet.write_merge(first_row, last_row, first_column, last_column, None)
        for row, column, value, bold, indent in cells:
            style = xlwt.easyxf(
                f"font: bold {'on' if bold else 'off'}; align: indent {indent}"
            )
            sheet.write(row, column, value, style)
        for row in hidden_rows:
            sheet.row(row).hidden = True
        for first, last in hidden_columns:
            for column in range(first, last + 1):
                sheet.col(column).hidden = True
        for row, height in row_heights:
            sheet.row(row).height_mismatch = True
            sheet.row(row).height = int(height * 20)
        workbook.save(xls_path)

        return read_xlsx(xlsx_path), read_xls(xls_path)

    return _write


def test_bold_and_both_kinds_of_indentation(write):
    xlsx, xls = write(
        [
            (0, 0, "Total", True, 0),
            (1, 0, "Lima", False, 2),
            (2, 0, "   Cusco", False, 0),
            (3, 0, 10, True, 1),
        ]
    )

    assert xlsx.sheets == xls.sheets
    cells = [(c.value, c.bold, c.indent) for c in xlsx.sheets[0].cells.values()]
    assert cells == [
        ("Total", True, 0),
        ("Lima", False, 2),
        ("   Cusco", False, 0),
        (10, True, 1),
    ]
    assert xlsx.warnings == xls.warnings == []


def test_merged_ranges_do_not_copy_the_value(write):
    xlsx, xls = write(
        [(0, 0, "Title", False, 0), (1, 1, "Group", False, 0)],
        merged=[(1, 1, 2, 3), (0, 0, 0, 3)],
    )

    assert xlsx.sheets == xls.sheets
    sheet = xlsx.sheets[0]
    assert sheet.merged == [Range(1, 1, 1, 4), Range(2, 2, 3, 4)]
    assert [str(block) for block in sheet.merged] == ["A1:D1", "B2:D3"]
    assert set(sheet.cells) == {(1, 1), (2, 2)}
    assert xlsx.warnings == xls.warnings == []


@pytest.mark.parametrize("last_row", [1, 5000])
def test_warns_about_content_covered_by_a_merged_range(write, last_row):
    xlsx, xls = write(
        [(0, 0, "Title", False, 0), (0, 1, "covered", False, 0)],
        merged=[(0, 0, last_row, 1)],
    )

    assert xlsx.sheets == xls.sheets
    assert xlsx.warnings == xls.warnings
    assert len(xlsx.warnings) == 1
    assert "covered by a merged range" in xlsx.warnings[0].message
    assert xlsx.warnings[0].cells == ("B1",)


def test_hidden_rows_and_columns_keep_their_values(write):
    xlsx, xls = write(
        [(row, column, 1, False, 0) for row in range(4) for column in range(8)],
        hidden_rows=[1],
        # One alone, and a group.
        hidden_columns=[(1, 1), (3, 5)],
    )

    assert xlsx.sheets == xls.sheets
    sheet = xlsx.sheets[0]
    assert len(sheet.cells) == 32
    assert sheet.hidden_rows == {2}
    assert sheet.hidden_columns == {2, 4, 5, 6}
    assert xlsx.warnings == xls.warnings
    assert len(xlsx.warnings) == 1
    # 8 cells in the row, and 4 columns in the other 3 rows.
    assert "hidden rows or columns" in xlsx.warnings[0].message
    assert xlsx.warnings[0].sheet == "Data"
    assert len(xlsx.warnings[0].cells) == 20


def test_hidden_columns_outside_the_used_range_are_ignored(write):
    xlsx, xls = write([(0, 0, 1, False, 0)], hidden_columns=[(3, 200)])

    assert xlsx.sheets == xls.sheets
    assert xlsx.sheets[0].hidden_columns == set()
    assert xlsx.warnings == xls.warnings == []


def test_warns_about_rows_too_short_to_read(write):
    xlsx, xls = write(
        [(0, 0, "Region", False, 0), (1, 0, 0, False, 0)], row_heights=[(1, 3)]
    )

    assert xlsx.sheets == xls.sheets
    assert xlsx.sheets[0].hidden_rows == set()
    assert xlsx.warnings == xls.warnings
    assert len(xlsx.warnings) == 1
    assert "too short to read" in xlsx.warnings[0].message
    assert xlsx.warnings[0].cells == ("A2",)


def test_rows_hidden_by_default(xlsx_file):
    # Excel can hide every row that the file does not describe.
    with zipfile.ZipFile(xlsx_file) as archive:
        parts = {name: archive.read(name).decode() for name in archive.namelist()}
    part = "xl/worksheets/sheet1.xml"
    parts[part] = re.sub(
        "<sheetFormatPr ", '<sheetFormatPr zeroHeight="1" ', parts[part]
    )
    with zipfile.ZipFile(xlsx_file, "w") as archive:
        for name, content in parts.items():
            archive.writestr(name, content)

    assert read_xlsx(xlsx_file).sheets[0].hidden_rows == {1}


@pytest.mark.parametrize(
    ("number_format", "divisor"),
    [
        ("General", 1),
        ("#,##0", 1),
        ("#,##0.00", 1),
        ("0%", 1),
        ("0000000000", 1),
        ("#,##0,", 1000),
        ("#,##0.0,", 1000),
        ("0,.0", 1000),
        ("#,##0.0,,", 1_000_000),
        ('#,##0,"K"', 1000),
        ("#,##0,_);(#,##0,)", 1000),
        ('0" a, b"', 1),
        (r"0\,", 1),
        ("[Red]0;[Blue]0,", 1),
    ],
)
def test_find_divisor(number_format, divisor):
    assert find_divisor(number_format) == divisor


def test_number_formats_that_change_what_a_person_sees(tmp_path):
    cells = [
        ("A1", 950_670_768.77, "#,##0.0,"),
        ("A2", 303_790_000, "0000000000"),
        ("A3", 0.15, "0%"),
        ("A4", 7, "General"),
    ]
    xlsx_path, xls_path = tmp_path / "report.xlsx", tmp_path / "report.xls"
    with xlsxwriter.Workbook(xlsx_path) as workbook:
        sheet = workbook.add_worksheet("Data")
        for name, value, number_format in cells:
            style = workbook.add_format({"num_format": number_format})
            sheet.write(name, value, style)
    workbook = xlwt.Workbook()
    sheet = workbook.add_sheet("Data")
    for row, (_, value, number_format) in enumerate(cells):
        sheet.write(row, 0, value, xlwt.easyxf(num_format_str=number_format))
    workbook.save(xls_path)

    xlsx, xls = read_xlsx(xlsx_path), read_xls(xls_path)

    assert xlsx.sheets == xls.sheets
    read = [
        (c.coordinate, c.value, c.number_format) for c in xlsx.sheets[0].cells.values()
    ]
    assert read == cells
    assert xlsx.warnings == xls.warnings
    assert len(xlsx.warnings) == 1
    assert "divided by 1,000" in xlsx.warnings[0].message
    assert xlsx.warnings[0].cells == ("A1",)


@pytest.mark.parametrize(
    ("merged", "hidden", "shown"),
    [
        # Excel shows the value in the part of the range that is visible.
        ((0, 1, 0, 4), {"hidden_columns": [(1, 2)]}, True),
        ((0, 1, 3, 1), {"hidden_rows": [0, 1]}, True),
        ((0, 1, 1, 4), {"hidden_rows": [0], "hidden_columns": [(1, 2)]}, True),
        # The range goes on after the last cell with content.
        ((0, 1, 0, 9), {"hidden_columns": [(1, 6)]}, True),
        ((0, 1, 0, 2), {"hidden_columns": [(1, 2)]}, False),
        ((0, 1, 1, 1), {"hidden_rows": [0, 1]}, False),
        ((0, 1, 1, 4), {"hidden_rows": [0, 1], "hidden_columns": [(1, 2)]}, False),
    ],
)
def test_a_merged_range_is_hidden_only_if_all_of_it_is(write, merged, hidden, shown):
    for book in write(
        [(0, 1, "2025", False, 0), (5, 6, "last", False, 0)], merged=[merged], **hidden
    ):
        sheet = book.sheets[0]
        assert sheet.is_hidden(sheet.cells[1, 2]) is not shown
        warned = {c for w in book.warnings if "hidden" in w.message for c in w.cells}
        assert ("B1" in warned) is not shown
        assert (RecipeBook(book).sheets[0].cell(1, "B") is not None) is shown
        sample = summarize(book)["sheets"][0]["sample"]["cells"]
        assert ("B1" in [cell["cell"] for cell in sample]) is shown
