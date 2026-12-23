"""Values that a number format hides, so the cell looks empty in Excel."""

import pytest
import xlsxwriter
import xlwt

from xltidy._shared import find_hidden_kinds, find_smallest_shown
from xltidy.checks import run_checks
from xltidy.inspection import render, show_cells
from xltidy.recipe import RecipeBook, Result, Table, Value
from xltidy.xls import read_xls
from xltidy.xlsx import read_xlsx

ALL = {"positive", "negative", "zero", "text"}


@pytest.mark.parametrize(
    ("number_format", "hidden"),
    [
        ("General", set()),
        ("@", set()),
        ("0.00", set()),
        ("yyyy-mm-dd", set()),
        ("[h]:mm", set()),
        ("[mm]", set()),
        (";;;", ALL),
        (";;", ALL - {"text"}),
        ("0;-0;;@", {"zero"}),
        ("0;;", {"negative", "zero"}),
        ("0;-0;0;", {"text"}),
        ("#,###", {"zero"}),
        ("#,##0", set()),
        ('""', ALL - {"text"}),
        ('" ";" ";" "', ALL - {"text"}),
        ("[Red];[Red];[Red];[Red]", ALL),
        ("**;**;**", ALL - {"text"}),
        # The mark of a literal, and a semicolon inside a text.
        ('0;-0;"-"', set()),
        ('0" ; "', set()),
        ("0\\;", set()),
        ("[$S/-280A] #,##0.00", set()),
        ("[$-409]mmm yy", set()),
        # The accounting formats of Excel.
        ('_(* #,##0_);_(* \\(#,##0\\);_(* "-"??_);_(@_)', set()),
        ('_ [$€]* #,##0.00_ ;_ [$€]* \\-#,##0.00_ ;_ [$€]* "-"??_ ;_ @_ ', set()),
        ("#\\ ###\\ ###", {"zero"}),
        # Conditions are not understood, so there is no warning.
        ("[=0];0", set()),
        ("[<5];;", set()),
    ],
)
def test_what_each_format_hides(number_format, hidden):
    assert find_hidden_kinds(number_format) == hidden


@pytest.mark.parametrize(
    ("number_format", "smallest"),
    [
        ("General", (0, 0)),
        ("0", (0, 0)),
        ("#,##0", (0, 0)),
        # Without a section for negatives, Excel does not show the sign either.
        ("#,###", (0.5, 0.5)),
        ("#\\ ###\\ ###", (0.5, 0.5)),
        ("#,###;#,###", (0.5, 0.5)),
        ("#,###;-#,###", (0.5, 0)),
        ("0;#", (0, 0.5)),
        # Each comma at the end divides by 1,000.
        ("#,###,", (500, 500)),
        ("#,,", (500_000, 500_000)),
        # The decimal point, the sign and the text are always shown.
        ("#.##", (0, 0)),
        ("#%", (0, 0)),
        ('#" kg"', (0, 0)),
        (";;;", (0, 0)),
        ("[<5]#", (0, 0)),
    ],
)
def test_the_smallest_number_that_each_format_shows(number_format, smallest):
    assert find_smallest_shown(number_format) == smallest


def write(tmp_path, cells, *, hide_zeros=False):
    """Build a column with each value and its format, in both file types."""
    with xlsxwriter.Workbook(tmp_path / "report.xlsx") as workbook:
        sheet = workbook.add_worksheet("Data")
        if hide_zeros:
            sheet.hide_zero()
        for row, (value, number_format) in enumerate(cells):
            style = workbook.add_format({"num_format": number_format})
            sheet.write(row, 0, value, style)
    workbook = xlwt.Workbook()
    sheet = workbook.add_sheet("Data")
    sheet.show_zero_values = not hide_zeros
    for row, (value, number_format) in enumerate(cells):
        style = xlwt.XFStyle()
        style.num_format_str = number_format
        sheet.write(row, 0, value, style)
    workbook.save(tmp_path / "report.xls")
    return [read_xlsx(tmp_path / "report.xlsx"), read_xls(tmp_path / "report.xls")]


CELLS = [
    (5, ";;;"),
    ("code", ";;;"),
    (5, "0;-0;;@"),
    (0, "0;-0;;@"),
    (-5, "0;;0"),
    (" ", ";;;"),
    (7, "0"),
]


def test_values_that_a_format_hides(tmp_path):
    for book in write(tmp_path, CELLS):
        hidden, zeros = book.warnings
        assert "number format of these cells hides" in hidden.message
        assert hidden.cells == ("A1", "A2", "A5")
        assert "zeros as empty cells" in zeros.message
        assert zeros.cells == ("A4",)
        marked = [cell.is_invisible for cell in RecipeBook(book).sheets[0].cells]
        assert marked == [True, True, False, False, True, False, False]
        assert "A1 5 [invisible" in render(show_cells(book, None, None))


def test_small_numbers_that_a_format_rounds_to_nothing(tmp_path):
    cells = [
        *((0.0002, "#,###"), (0.5, "#,###"), (400, "#,###,"), (600, "#,###,")),
        # What is left of a subtraction that should be zero.
        (0.3 - 0.1 - 0.2, "#,###;#,###"),
        (0.0002, "0"),
        (-0.2, "#,###"),
    ]
    for book in write(tmp_path, cells):
        [scaled] = [w for w in book.warnings if "divided by" in w.message]
        assert scaled.cells == ("A3", "A4")
        hidden, zeros = [w for w in book.warnings if w is not scaled]
        assert "number format of these cells hides" in hidden.message
        assert hidden.cells == ("A1", "A3", "A7")
        assert "zeros as empty cells" in zeros.message
        assert zeros.cells == ("A5",)


def test_a_sheet_that_hides_its_zeros(tmp_path):
    cells = [(0, "0"), (5, "0"), (0, "0.00"), ("0", "0"), (0, '0;-0;"-"')]
    for book in write(tmp_path, cells, hide_zeros=True):
        [zeros] = book.warnings
        assert "zeros as empty cells" in zeros.message
        assert zeros.cells == ("A1", "A3")
        # Excel shows the "-" of the last one.
        # Zeros are common, so they are not marked one by one.
        assert not any(cell.is_invisible for cell in RecipeBook(book).sheets[0].cells)
    for book in write(tmp_path, cells):
        assert book.warnings == []


def test_check_warns_if_it_is_in_a_table(tmp_path):
    for book in write(tmp_path, [(5, ";;;"), (0, "0;-0;;@"), (0.2, "#,###")]):
        rows = [
            {"n": Value(5, "Data!A1")},
            {"n": Value(0, "Data!A2")},
            {"n": Value(0.2, "Data!A3")},
        ]

        report = run_checks(book, Result([Table("t", rows)])).report

        [finding] = [f for m, f in report.warnings.items() if "may not show" in m]
        assert finding.examples == ["'Data', A1: 5", "'Data', A3: 0.2"]
