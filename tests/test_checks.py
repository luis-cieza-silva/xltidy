import pytest

from xltidy.book import Book, Visibility
from xltidy.checks import check_names, mark_hidden
from xltidy.detect import FileType
from xltidy.recipe import InvalidResultError, Result, Table, Value

from .test_coverage_check import make_sheet


def check(table, column):
    return check_names(Result([Table(table, [{column: Value(1, "S!A1")}])]))


@pytest.mark.parametrize("name", ["exportaciones", "valor_fob_usd", "t2", "地区"])
def test_good_names(name):
    assert not check(name, name).warnings


@pytest.mark.parametrize(
    ("name", "better"),
    [
        ("Exports", "exports"),
        ("Año fiscal", "anio_fiscal"),
        ("Niños", "ninos"),
        ("valor (US$)", "valor_us"),
        ("región", "region"),
        ("a\x1b[2J", "a_2j"),
    ],
)
def test_names_that_are_hard_to_use(name, better):
    report = check("data", name)

    assert report.passed
    [finding] = report.warnings.values()
    assert finding.count == 1
    assert finding.examples[0].endswith(f": {better} is better")
    assert "\x1b" not in report.render()


def test_the_name_of_the_table_is_checked_too():
    assert "Table 'My Table': my_table is better" in check("My Table", "a").render()


@pytest.mark.parametrize(
    ("name", "problem"),
    [
        ("x" * 32, "it has 32 characters, and the limit is 31"),
        ("a/b", "a character that Excel does not accept"),
        ("history", "Excel keeps that name for itself"),
    ],
)
def test_a_name_that_excel_does_not_accept_fails(name, problem):
    result = Result([Table(name, [{"a": Value(1, "S!A1")}])])

    report = check_names(result)
    assert not report.passed
    assert problem in report.render()
    # It can be saved as CSV.
    assert check_names(result, for_excel=False).passed


def test_the_longest_name_that_excel_accepts():
    assert check("x" * 31, "a").passed


def mark(sheet, *rows, **options):
    book = Book("report.xlsx", FileType.XLSX, [sheet])
    [table] = mark_hidden(book, Result([Table("t", list(rows), **options)])).tables
    return table


ROWS = [
    {"year": Value(2023, "S!A1"), "value": Value(1, "S!B1")},
    {"year": Value(2024, "S!A2"), "value": Value(2, "S!B2")},
]


def test_rows_from_hidden_content_are_marked():
    sheet = make_sheet([[2023, 1], [2024, 2]], "S", hidden_rows={1})

    table = mark(sheet, *ROWS)

    assert table.columns == ["year", "value", "hidden_in_excel"]
    assert [row["hidden_in_excel"].value for row in table.rows] == [True, False]
    assert mark(sheet, *ROWS, hidden_column="oculto").columns[-1] == "oculto"


def test_every_row_of_a_hidden_sheet_is_marked():
    sheet = make_sheet([[2023, 1], [2024, 2]], "S", visibility=Visibility.HIDDEN)

    assert all(row["hidden_in_excel"].value for row in mark(sheet, *ROWS).rows)


def test_a_table_without_hidden_content_does_not_change():
    sheet = make_sheet([[2023, 1], [2024, 2], ["x"]], "S", hidden_rows={3})

    assert mark(sheet, *ROWS).columns == ["year", "value"]


def test_the_column_that_marks_the_rows_cannot_replace_another():
    sheet = make_sheet([[2023, 1], [2024, 2]], "S", hidden_rows={1})

    with pytest.raises(InvalidResultError, match="already has a column 'value'"):
        mark(sheet, *ROWS, hidden_column="value")
