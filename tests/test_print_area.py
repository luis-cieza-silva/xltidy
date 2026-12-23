"""The print area can be the published table, or an old part of it."""

import struct
import zipfile

import pytest
import xlsxwriter
import xlwt

from xltidy.book import Range
from xltidy.inspection import render, summarize
from xltidy.recipe import RecipeBook
from xltidy.xls import read_xls
from xltidy.xlsx import read_xlsx

from .test_coverage_check import make_sheet
from .test_human import draw, make_book


@pytest.mark.parametrize(
    ("area", "expected"),
    [
        ("'My data'!$A$1:$B$2", [Range(1, 1, 2, 2)]),
        (
            "'My data'!$A$1:$B$2,'My data'!$D$4:$E$9",
            [Range(1, 1, 2, 2), Range(4, 4, 9, 5)],
        ),
        ("'My data'!$C$7", [Range(7, 3, 7, 3)]),
        ("'My data'!$A:$C", [Range(1, 1, 1_048_576, 3)]),
        ("'My data'!$2:$9", [Range(2, 1, 9, 16_384)]),
        # Excel writes two quotes for each one in the name.
        ("'It''s, a!b'!$A$1:$B$2", [Range(1, 1, 2, 2)]),
        # Deleted areas and formulas.
        ("#REF!", []),
        ("'My data'!#REF!", []),
        ("'My data'!$A$1:$B$2,'My data'!#REF!", []),
        ("OFFSET('My data'!$A$1,0,0,5,5)", []),
        (None, []),
    ],
)
def test_xlsx(tmp_path, area, expected):
    path = tmp_path / "report.xlsx"
    with xlsxwriter.Workbook(path) as workbook:
        workbook.add_worksheet("Other").write("A1", 1)
        # The sheets with a chart count for the position of the next ones.
        chart = workbook.add_chart({"type": "bar"})
        chart.add_series({"values": "=Other!$A$1"})
        workbook.add_chartsheet("Chart").set_chart(chart)
        workbook.add_worksheet("My data").write("A1", 1)
    if area:
        add_print_area(path, 2, area)

    assert [s.print_areas for s in read_xlsx(path).sheets] == [[], [], expected]


def add_print_area(path, sheet, area):
    """Write the name as it is, because no library writes all that Excel can."""
    with zipfile.ZipFile(path) as file:
        parts = {name: file.read(name) for name in file.namelist()}
    name = (
        f'<definedNames><definedName name="_xlnm.Print_Area" localSheetId="{sheet}">'
        f"{area}</definedName></definedNames>"
    ).encode()
    content = parts["xl/workbook.xml"]
    parts["xl/workbook.xml"] = content.replace(b"</sheets>", b"</sheets>" + name)
    with zipfile.ZipFile(path, "w") as file:
        for part, data in parts.items():
            file.writestr(part, data)


class XlsWithPrintArea(xlwt.Workbook):
    """xlwt does not write print areas, so add the record of the name."""

    formula = b""

    def _Workbook__all_links_rec(self):
        # Built in, one letter, for the second sheet, and 6 means Print_Area.
        size = len(self.formula)
        name = struct.pack("<HBBHHHBBBB", 0x20, 0, 1, size, 0, 2, 0, 0, 0, 0)
        name += b"\0\x06" + self.formula
        links = super()._Workbook__all_links_rec()
        return links + struct.pack("<HH", 0x18, len(name)) + name


def area_token(*coordinates):
    # The 1 is the position of "Data" in the list of cited sheets.
    return struct.pack("<BHHHHH", 0x3B, 1, *coordinates)


@pytest.mark.parametrize(
    ("formula", "expected"),
    [
        (area_token(1, 8, 0, 3), [Range(2, 1, 9, 4)]),
        # Two areas, and the sign that joins them.
        (
            area_token(0, 1, 0, 1) + area_token(3, 8, 3, 4) + b"\x10",
            [Range(1, 1, 2, 2), Range(4, 4, 9, 5)],
        ),
        # An area that was deleted.
        (struct.pack("<BH8x", 0x3D, 1), []),
    ],
)
def test_xls(tmp_path, formula, expected):
    workbook = XlsWithPrintArea()
    workbook.formula = formula
    # A formula that cites the other sheet makes xlwt write the list of sheets.
    other, data = workbook.add_sheet("Other"), workbook.add_sheet("Data")
    other.write(0, 0, xlwt.Formula("Data!A1"))
    data.write(0, 0, 1)
    workbook.save(tmp_path / "report.xls")

    assert [s.print_areas for s in read_xls(tmp_path / "report.xls").sheets] == [
        *([], expected)
    ]


ROWS = [
    ["Region", 2024, None, "check"],
    ["Lima", 1, None, 10],
    ["Source", None, None, " "],
    *[[None, None, None, n] for n in range(20)],
]


def test_inspect_shows_it_and_takes_the_sample_from_it():
    sheet = make_sheet(ROWS, print_areas=[Range.parse("A1:B3")])
    summary = summarize(make_book(sheet))
    [described] = summary["sheets"]

    # Without the cell with only a space.
    assert described["print_area"] == {
        "ranges": ["A1:B3"],
        "cells_outside": 22,
        "first_outside": "D1",
        "next_columns": [],
    }
    assert [cell["cell"] for cell in described["sample"]["cells"]] == [
        *("A1", "B1", "A2", "B2", "A3")
    ]
    text = render(summary)
    assert "  Print area: A1:B3. With content outside: 22 cells, from D1" in text
    human = draw(lambda s: s.show_summary(summary, {"sheets": []}, "report.xlsx"))
    assert "! Data: 22 cells outside of A1:B3, from D1." in human


def test_the_notes_below_the_area_stay_in_the_sample():
    sheet = make_sheet(ROWS, print_areas=[Range.parse("A1:B2")])

    sample = summarize(make_book(sheet))["sheets"][0]["sample"]

    assert [cell["cell"] for cell in sample["cells"]] == ["A1", "B1", "A2", "B2", "A3"]


def test_an_old_area_does_not_hide_the_newest_years():
    rows = [
        ["Region", 2023, 2024, 2025, None, "check"],
        ["Lima", 1, 2, 3, None, 10],
    ]
    sheet = make_sheet(rows, print_areas=[Range.parse("A1:B2")])
    summary = summarize(make_book(sheet))
    [described] = summary["sheets"]

    assert described["print_area"]["next_columns"] == ["C:D"]
    assert [cell["cell"] for cell in described["sample"]["cells"]] == [
        *("A1", "B1", "C1", "D1", "A2", "B2", "C2", "D2")
    ]
    assert "may continue outside of the print area, in: C:D" in render(summary)
    human = draw(lambda s: s.show_summary(summary, {"sheets": []}, "report.xlsx"))
    assert "The table may continue in C:D." in " ".join(human.split())


def test_hidden_columns_do_not_cut_the_table():
    rows = [["Region", 2023, 2024, 2025], ["Lima", 1, 2, 3]]
    area = Range.parse("A1:B2")
    sheet = make_sheet(rows, print_areas=[area], hidden_columns={3})

    [described] = summarize(make_book(sheet))["sheets"]

    assert described["print_area"]["next_columns"] == ["D"]


def test_an_area_without_content_does_not_leave_the_sample_empty():
    sheet = make_sheet(ROWS, print_areas=[Range.parse("X1:Z9")])

    sample = summarize(make_book(sheet))["sheets"][0]["sample"]

    assert not sample["only_print_columns"]
    assert sample["cells"][0]["cell"] == "A1"


def test_hidden_cells_outside_are_not_counted_twice():
    sheet = make_sheet(ROWS, print_areas=[Range.parse("A1:B3")], hidden_columns={4})

    area = summarize(make_book(sheet))["sheets"][0]["print_area"]
    assert area["cells_outside"] == 0


def test_recipes_can_read_it():
    area = Range.parse("A1:B3")
    sheet = RecipeBook(make_book(make_sheet(ROWS, print_areas=[area]))).sheets[0]

    assert sheet.print_areas == [area]
    outside = [c for c in sheet.cells if (c.row, c.column) not in area]
    assert len(outside) == 23
