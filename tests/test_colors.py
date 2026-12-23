"""Text that nobody can see, because it has the color of its background."""

import openpyxl
import pytest
import xlsxwriter
import xlwt
from openpyxl.styles import Color, Font, PatternFill

from xltidy.book import Book
from xltidy.checks import run_checks
from xltidy.colors import is_same_color, read_theme
from xltidy.inspection import render, show_cells
from xltidy.recipe import Discard, RecipeBook, Result, Table, Value
from xltidy.xls import read_xls
from xltidy.xlsx import read_xlsx

from .test_human import draw

# The text, the background, and if they are the same.
CASES = [
    (None, None, False),
    ("white", None, True),
    ("white", "white", True),
    ("white", "black", False),
    ("black", "black", True),
    (None, "black", True),
    (None, "white", False),
    ("red", "red", True),
    ("red", None, False),
]


def write(tmp_path, cases) -> list[Book]:
    """Build a sheet in both formats, with one case in each row."""
    with xlsxwriter.Workbook(tmp_path / "report.xlsx") as workbook:
        sheet = workbook.add_worksheet("Data")
        for row, (text, background, _) in enumerate(cases):
            style = {"font_color": text} if text else {}
            if background:
                style |= {"pattern": 1, "fg_color": background}
            sheet.write(row, 0, row, workbook.add_format(style))

    workbook = xlwt.Workbook()
    sheet = workbook.add_sheet("Data")
    for row, (text, background, _) in enumerate(cases):
        style = f"font: color {text};" if text else ""
        if background:
            style += f"pattern: pattern solid, fore_colour {background};"
        sheet.write(row, 0, row, xlwt.easyxf(style))
    workbook.save(tmp_path / "report.xls")
    return [read_xlsx(tmp_path / "report.xlsx"), read_xls(tmp_path / "report.xls")]


def test_text_with_the_color_of_its_background(tmp_path):
    for book in write(tmp_path, CASES):
        cells = book.sheets[0].cells.values()
        assert [c.has_background_color for c in cells] == [same for *_, same in CASES]
        [warning] = book.warnings
        assert "color of its background" in warning.message
        assert warning.cells == ("A2", "A3", "A5", "A6", "A8")


def color_book(tmp_path, *cells) -> list[bool]:
    """Build cells with a font color and a fill, and tell which are invisible."""
    workbook = openpyxl.Workbook()
    for row, (color, fill) in enumerate(cells, start=1):
        cell = workbook.active.cell(row, 1, "text")
        cell.font = Font(color=color)
        if fill:
            cell.fill = fill
    workbook.save(tmp_path / "colors.xlsx")
    sheet = read_xlsx(tmp_path / "colors.xlsx").sheets[0]
    return [cell.has_background_color for cell in sheet.cells.values()]


def solid(**color):
    return PatternFill("solid", fgColor=Color(**color))


def test_colors_of_the_theme_and_of_the_palette(tmp_path):
    white, black = Color(theme=0), Color(theme=1)

    assert color_book(
        tmp_path,
        (white, None),
        (black, None),
        (white, solid(theme=1)),
        (Color(theme=4), solid(theme=4)),
        (Color(theme=4), solid(theme=4, tint=0.4)),
        # A white made darker is gray.
        (Color(theme=0, tint=-0.25), None),
        (Color(theme=0, tint=-0.25), solid(theme=0, tint=-0.25)),
        (Color(indexed=9), None),
        (Color(indexed=8), None),
        (Color(indexed=64), solid(theme=1)),
        # With and without transparency, which Excel ignores.
        (Color(rgb="00FFFFFF"), None),
        (Color(rgb="FFFFFFFF"), None),
        (Color(auto=True), None),
    ) == [
        *(True, False, False, True, False, False, True),
        *(True, False, True, True, True, False),
    ]


def test_a_color_that_is_not_understood_gives_no_warning(tmp_path):
    assert color_book(
        tmp_path,
        (Color(theme=50), solid(theme=50)),
        (Color(rgb="FFFFFFFF"), PatternFill("gray125")),
        (Color(rgb="FFFFFFFF"), solid(auto=True)),
    ) == [False, False, False]
    assert not is_same_color(None, None)


def test_the_theme_can_have_its_own_colors():
    theme = (
        b'<a:clrScheme><a:dk1><a:sysClr val="windowText" lastClr="101010"/></a:dk1>'
        b'<a:lt1><a:srgbClr val="FAFAFA"/></a:lt1></a:clrScheme>'
    )

    assert read_theme(theme)[:3] == [(250, 250, 250), (16, 16, 16), None]
    assert read_theme(None)[:2] == [(255, 255, 255), (0, 0, 0)]


def test_it_is_marked_for_agents_people_and_recipes(tmp_path):
    book = write(tmp_path, [("white", None, True), (None, None, False)])[0]
    data = show_cells(book, None, None)

    assert "A1 0 [invisible" in render(data)
    text = draw(lambda screen: screen.show_sheet(data))
    assert "look empty in Excel, shown in gray: 1." in text
    cells = RecipeBook(book).sheets[0].cells
    assert [cell.is_invisible for cell in cells] == [True, False]


@pytest.mark.parametrize("is_used", [True, False])
def test_check_warns_only_if_it_is_in_a_table(tmp_path, is_used):
    book = write(tmp_path, [("white", None, True), (None, None, False)])[0]
    used, other = ("A1", "A2") if is_used else ("A2", "A1")
    value = Value(0 if is_used else 1, f"Data!{used}")
    result = Result([Table("t", [{"n": value}])], [Discard("Data", other, "leftover")])

    report = run_checks(book, result).report

    assert report.passed
    assert any("Excel may not show, because" in m for m in report.warnings) is is_used


def test_only_spaces_are_not_marked(tmp_path):
    path = tmp_path / "report.xlsx"
    with xlsxwriter.Workbook(path) as workbook:
        white = workbook.add_format({"font_color": "white"})
        workbook.add_worksheet().write_row(0, 0, ["  ", "x"], white)
    book = read_xlsx(path)

    cells = show_cells(book, None, None)["cells"]

    assert book.warnings[0].cells == ("B1",)
    assert ["invisible" in cell for cell in cells] == [False, True]


def test_hidden_cells_do_not_repeat_the_warning(tmp_path):
    path = tmp_path / "report.xlsx"
    with xlsxwriter.Workbook(path) as workbook:
        sheet = workbook.add_worksheet()
        white = workbook.add_format({"font_color": "white"})
        sheet.write_row(0, 0, ["a", " "], white)
        sheet.write(1, 0, "b")
        sheet.set_row(0, None, None, {"hidden": True})

    assert ["hidden rows" in w.message for w in read_xlsx(path).warnings] == [True]
