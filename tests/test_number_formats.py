"""Values that a number format hides, so the cell looks empty in Excel."""

import pytest
import xlsxwriter
import xlwt

from xltidy._shared import find_hidden_kinds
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


def write(tmp_path, cells):
    """Build a column with each value and its format, in both file types."""
    with xlsxwriter.Workbook(tmp_path / "report.xlsx") as workbook:
        sheet = workbook.add_worksheet("Data")
        for row, (value, number_format) in enumerate(cells):
            style = workbook.add_format({"num_format": number_format})
            sheet.write(row, 0, value, style)
    workbook = xlwt.Workbook()
    sheet = workbook.add_sheet("Data")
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


def test_check_warns_if_it_is_in_a_table(tmp_path):
    for book in write(tmp_path, [(5, ";;;"), (0, "0;-0;;@")]):
        rows = [{"n": Value(5, "Data!A1")}, {"n": Value(0, "Data!A2")}]

        report = run_checks(book, Result([Table("t", rows)])).report

        [finding] = [f for m, f in report.warnings.items() if "may not show" in m]
        assert finding.examples == ["'Data', A1: 5"]
