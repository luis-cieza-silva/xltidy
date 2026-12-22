import pytest
import xlsxwriter
from typer.testing import CliRunner

from xltidy.book import Book, CellType
from xltidy.checks import run_checks
from xltidy.cli import app
from xltidy.detect import FileType
from xltidy.fillers import filler_warnings
from xltidy.recipe import Result, Table, Value

from .test_coverage_check import make_sheet
from .test_human import draw_cells


def make_book(*sheets):
    return Book("report.xlsx", FileType.XLSX, list(sheets))


def find(rows):
    return [(w.message, w.cells) for w in filler_warnings(make_book(make_sheet(rows)))]


@pytest.mark.parametrize("number", [-999999.999, -99, -999, -9999.99, -99999999])
def test_a_repeated_number_of_nines_is_found(number):
    [(message, cells)] = find([["a", number], ["b", number], ["c", 5]])

    assert message.startswith(f"The number {number} repeats")
    assert cells == ("B1", "B2")


@pytest.mark.parametrize(
    "number",
    [
        *(99, 999999.999, -9, -9.9, -0.99, -98, -1000),
        # A -100 after a calculation.
        -99.99999999999999,
    ],
)
def test_a_normal_number_can_repeat(number):
    assert find([[number], [number]]) == []


def test_a_number_that_appears_once_gives_no_warning():
    assert find([[-99], [-999999.999]]) == []


def test_other_types_of_cells_are_ignored():
    sheet = make_sheet([[-999, -999], ["-999", "-999"]])
    for column in (1, 2):
        sheet.cells[1, column] = type(sheet.cells[1, 1])(
            1, column, None, CellType.NOT_CALCULATED
        )

    assert filler_warnings(make_book(sheet)) == []


def test_sums_are_found():
    filler = -999999.999
    rows = [[filler, filler, filler + filler], [sum([filler] * 7), -1999999.99, 3]]

    assert find(rows) == [
        ("The number -999999.999 repeats, so it may stand for missing data.",)
        + (("A1", "B1"),),
        ("These numbers may be sums of -999999.999, which is missing data.",)
        + (("C1", "A2"),),
    ]


def test_ten_times_the_number_is_a_sum_too():
    warnings = find([[-999999.999] * 3, [-9999999.99] * 2])

    assert [cells for _, cells in warnings] == [("A1", "B1", "C1"), ("A2", "B2")]
    assert warnings[1][0].startswith("These numbers may be sums of -999999.999")


def test_sums_of_short_numbers_are_too_common():
    assert len(find([[-99, -99, -198]])) == 1


def test_it_can_repeat_in_different_sheets():
    book = make_book(make_sheet([[-999]], "A"), make_sheet([[-999]], "B"))

    assert [(w.sheet, w.cells) for w in filler_warnings(book)] == [
        ("A", ("A1",)),
        ("B", ("A1",)),
    ]


def test_check_warns_if_it_is_in_a_table():
    book = make_book(make_sheet([[-999.9, -999.9, -999.9, 4]]))
    row = {"a": Value(-999.9, "Data!A1"), "b": Value(4, "Data!D1")}

    checked = run_checks(book, Result([Table("t", [row])]))

    [finding] = checked.fillers.warnings.values()
    assert finding.examples == ["Table 't', row 1, column 'a': -999.9"]
    assert "Table 't', row 1, column 'a': -999.9" in checked.render()


def test_people_see_it_without_rounding():
    lines = draw_cells([[-999999.999, -999998.999]])

    assert "-999,999.999" in lines[1]
    assert "-999,999.00" in lines[1]


@pytest.mark.parametrize("options", [[], ["--ai"]])
def test_inspect_warns(tmp_path, options):
    path = tmp_path / "report.xlsx"
    with xlsxwriter.Workbook(path) as workbook:
        sheet = workbook.add_worksheet()
        sheet.write_column(0, 0, [-999999.999, -999999.999])

    output = CliRunner().invoke(app, ["inspect", str(path), *options]).output

    assert "The number -999999.999 repeats" in output


def test_a_recipe_can_leave_it_empty():
    filler = -999999.999
    book = make_book(make_sheet([[filler, filler, filler * 2, 4, -99]]))

    def check(origin):
        row = {"a": Value(None, origin), "b": Value(4, "Data!D1")}
        return run_checks(book, Result([Table("t", [row])]))

    for origin in ("Data!A1", "Data!C1"):
        checked = check(origin)
        assert checked.origins.passed
        assert "may stand for missing data" in checked.origins.render()
        assert not checked.fillers.warnings
    # A figure cannot be lost, nor a number of nines that appears only once.
    assert not check("Data!D1").origins.passed
    assert not check("Data!E1").origins.passed
    assert not check(["Data!A1", "Data!D1"]).origins.passed
