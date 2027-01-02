import pytest
import xlsxwriter
import xlwt

from driftmend._shared import find_format_problem, is_invisible
from driftmend.book import Cell, CellType
from driftmend.inspection import render, show_cells
from driftmend.xls import read_xls
from driftmend.xlsx import read_xlsx

ALL = {"positive", "negative", "zero", "text"}
NEVER = float("inf")


def find_problem(value, number_format):
    kind = CellType.TEXT if isinstance(value, str) else CellType.NUMBER
    return find_format_problem(Cell(1, 1, value, kind, number_format=number_format))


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
        ('0;-0;"-"', set()),
        ('0" ; "', set()),
        ("0\\;", set()),
        ("[$S/-280A] #,##0.00", set()),
        ("[$-409]mmm yy", set()),
        ('_(* #,##0_);_(* \\(#,##0\\);_(* "-"??_);_(@_)', set()),
        ('_ [$€]* #,##0.00_ ;_ [$€]* \\-#,##0.00_ ;_ [$€]* "-"??_ ;_ @_ ', set()),
        ("#\\ ###\\ ###", {"zero"}),
        ("[=0];0", set()),
        ("[<5];;", set()),
    ],
)
def test_what_each_format_hides(number_format, hidden):
    values = {"positive": 10**9, "negative": -(10**9), "zero": 0, "text": "code"}
    problems = {kind: find_problem(v, number_format) for kind, v in values.items()}

    assert {kind for kind, problem in problems.items() if problem} == hidden
    assert problems["zero"] in (None, "zero")
    assert {problems[kind] for kind in hidden - {"zero"}} <= {"value"}


@pytest.mark.parametrize(
    ("number_format", "smallest"),
    [
        ("General", (0, 0)),
        ("0", (0, 0)),
        ("#,##0", (0, 0)),
        ("#,###", (0.5, 0.5)),
        ("#\\ ###\\ ###", (0.5, 0.5)),
        ("#,###;#,###", (0.5, 0.5)),
        ("#,###;-#,###", (0.5, 0)),
        ("0;#", (0, 0.5)),
        ("#,###,", (500, 500)),
        ("#,,", (500_000, 500_000)),
        ("#.##", (0, 0)),
        ("#%", (0, 0)),
        ('#" kg"', (0, 0)),
        (";;;", (NEVER, NEVER)),
        ("[<5]#", (0, 0)),
    ],
)
def test_the_smallest_number_that_each_format_shows(number_format, smallest):
    for sign, limit in zip((1, -1), smallest, strict=True):
        for size in (0.001, 0.499, 0.5, 499, 500, 499_999, 500_000):
            problem = "value" if size < limit else None
            assert find_problem(sign * size, number_format) == problem


def write(tmp_path, cells, *, hide_zeros=False):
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
        marked = [is_invisible(cell) for cell in book.sheets[0].cells.values()]
        assert marked == [True, True, False, False, True, False, False]
        assert "A1 5 [invisible" in render(show_cells(book, None, None))


def test_small_numbers_that_a_format_rounds_to_nothing(tmp_path):
    cells = [
        *((0.0002, "#,###"), (0.5, "#,###"), (400, "#,###,"), (600, "#,###,")),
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
        assert not any(map(is_invisible, book.sheets[0].cells.values()))
    for book in write(tmp_path, cells):
        assert book.warnings == []
