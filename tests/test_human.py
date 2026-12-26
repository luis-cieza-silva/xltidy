"""What people see. The complete output, for AI agents, is tested with each command."""

import io
from datetime import date, datetime

import pytest
import xlsxwriter
from rich.console import Console
from typer.testing import CliRunner

from xltidy._shared import HIDDEN_WARNING
from xltidy.book import Book, BookWarning, Cell, CellType, Visibility
from xltidy.checks import DOUBTS, run_checks
from xltidy.cli import app
from xltidy.detect import FileType
from xltidy.human import Screen
from xltidy.inspection import (
    list_sheets,
    render,
    show_cells,
    show_differences,
    summarize,
)
from xltidy.recipe import Discard, Result, Table, Total, Value

from .test_coverage_check import make_sheet
from .test_program import RECIPE

DOUBTFUL_RECIPE = """
from xltidy.recipe import Discard, Result, Table


def transform(book):
    [sheet] = book.sheets
    figures = [{"figure": sheet.value(2, "A")}]
    return Result([Table("t", figures)], [Discard(sheet.name, "A1", "header"),
                                          Discard(sheet.name, "A3", "repeated")])
"""


def draw(show, width=100, encoding="utf-8", **options):
    """Return what `show` prints on a terminal of this width."""
    file = io.TextIOWrapper(io.BytesIO(), encoding=encoding, newline="")
    show(Screen(Console(file=file, width=width, highlight=False, **options)))
    file.flush()
    return file.buffer.getvalue().decode(encoding)


def make_book(*sheets):
    return Book("report.xlsx", FileType.XLSX, list(sheets))


def draw_cells(rows, width=100, cells=None, **options):
    book = make_book(make_sheet(rows, **options))
    data = show_cells(book, None, cells)
    text = draw(lambda screen: screen.show_sheet(data), width)
    return text.partition("\nCells ")[2].splitlines()[1:]


ROWS = [
    ["Exports by sector, 2024"],
    ["Sector", "Jan", "Feb"],
    ["Copper", 1258549981.34, 0.8345160538837944],
    ["Year", 2024, 5],
]


def test_cells_are_placed_as_in_excel():
    lines = draw_cells(ROWS)

    assert lines[:5] == [
        "     A       B                 C",
        "  1  Exports by sector, 2024",
        "  2  Sector  Jan               Feb",
        "  3  Copper  1,258,549,981.34  0.8345",
        "  4  Year                2024       5",
    ]
    assert "Some numbers are rounded here to be easy to read, not in the file." in lines


def test_a_long_text_never_covers_another_cell():
    lines = draw_cells([["x" * 60, "next"], ["y" * 60, None]])

    assert lines[1] == f"  1  {'x' * 23}…  next"
    assert lines[2] == f"  2  {'y' * 60}"


def test_a_gap_between_rows_is_visible():
    lines = draw_cells([["a"], [None], [None], ["b"]])

    assert lines[1:4] == ["  1  a", "", "  4  b"]


def test_columns_that_do_not_fit_are_counted():
    lines = draw_cells([[f"column {n}" for n in range(20)]], width=60)

    assert all(len(line) <= 60 for line in lines)
    assert "… 15 more columns on the right." in "\n".join(lines)


def test_dates_are_written_as_in_check():
    values = [date(2026, 8, 31), datetime(2026, 8, 31), datetime(2026, 8, 31, 9, 30)]
    sheet = make_sheet([[None], [None], [None], ["T00:00:00"]])
    for row, value in enumerate(values, start=1):
        sheet.cells[row, 1] = Cell(row, 1, value, CellType.DATE)

    text = draw(lambda s: s.show_sheet(show_cells(make_book(sheet), None, None)))

    lines = text.partition("\nCells ")[2].splitlines()[2:]
    assert [line.split(maxsplit=1)[1] for line in lines[:4]] == [
        *("2026-08-31", "2026-08-31", "2026-08-31 09:30:00", "T00:00:00")
    ]


def test_hidden_cells_are_mentioned():
    text = "\n".join(draw_cells([["a"], ["b"]], hidden_rows={2}))

    assert "Excel hides, shown in gray: 1." in text


@pytest.mark.parametrize(
    ("value", "shown"),
    [
        (0, "0"),
        (2024, "2024"),
        (1234567, "1,234,567"),
        (-0.5, "-0.5"),
        (1234.5, "1,234.50"),
        (0.00001234, "1.23e-05"),
        (True, "TRUE"),
    ],
)
def test_numbers(value, shown):
    sheet = make_sheet([[value]])
    if value is True:
        sheet.cells[1, 1] = type(sheet.cells[1, 1])(1, 1, True, CellType.BOOLEAN)
    data = show_cells(make_book(sheet), None, None)

    assert f"  1  {shown:>3}\n" in draw(lambda screen: screen.show_sheet(data))


def test_hidden_content_has_its_own_section():
    rows = [["Region", 2023, 2024], ["Lima", 1, 2], ["Cusco", 3, 4]]
    secret = make_sheet([["draft"]], "Secret", visibility=Visibility.HIDDEN)
    book = make_book(make_sheet(rows, hidden_columns={2}), secret)

    summary, sheets = summarize(book), list_sheets(book)
    text = draw(lambda screen: screen.show_summary(summary, sheets, "report.xlsx"))

    assert "Hidden in Excel\n" in text
    assert (
        "! Data: column B, 3 cells. Similar to the visible table next to it.\n" in text
    )
    assert "! Secret: the whole sheet, 1 cell.\n" in text


def test_hidden_content_is_mentioned_with_too_many_sheets():
    book = make_book(
        *(make_sheet([["a"], ["b"]], f"S{n}", hidden_rows={2}) for n in range(900))
    )
    book.warnings = [BookWarning(HIDDEN_WARNING, "S1", ("A2",))]
    summary, sheets = summarize(book), list_sheets(book)
    assert "omitted" in summary

    text = draw(lambda screen: screen.show_summary(summary, sheets, "report.xlsx"))

    assert "Hidden in Excel" not in text
    assert HIDDEN_WARNING in text


def test_the_summary_shows_each_sheet_in_one_line():
    sheets = [make_sheet(ROWS, f"20{n}") for n in range(10, 60)]
    book = make_book(*sheets)

    text = draw(
        lambda s: s.show_summary(summarize(book), list_sheets(book), "my report.xlsx")
    )

    assert "2010      10  A1:C4" in " ".join(text.split("  1  ")[1].split("\n")[:1])
    assert "… 10 more. Use --list-sheets to see all." in text
    assert "First rows of 2010" in text
    assert "xltidy inspect 'my report.xlsx' --sheet 2010" in text
    assert len(text.splitlines()) < 70


def check(rows, *values, discarded=(), totals=()):
    table = Table("prices", [{"n": Value(*v), "file": FILE} for v in values])
    result = Result([table], list(discarded), list(totals))
    checked = run_checks(make_book(make_sheet(rows)), result)
    return draw(lambda screen: screen.show_checked(checked))


FILE = Value("report.xlsx", "file:report.xlsx")


def test_a_right_result():
    values = [(n, f"Data!A{n}") for n in range(1, 8)]

    text = check(
        [[1], [2], [3], [4], [5], [6], [7], [28]],
        *values,
        discarded=[Discard("Data", "A8", "total")],
        totals=[Total("Data!A8", "Data!A1:A7")],
    )

    assert "  prices  7 rows" in text
    assert "… 2 more rows" in text
    assert text.startswith("\n✓ The checks found no problems.")
    assert "8  in total" in text
    assert "7  in the tables" in text
    assert "1  totals: they add up other numbers" in text
    assert "✓  Every value is in the cells it cites  14 values" in text
    assert "✓  Totals add up                         1 of 1 totals" in text
    assert "What is wrong" not in text
    assert "Please review" not in text


def test_figures_that_are_missing_go_first():
    rows = [["City", "Jan", "Feb", "Mar", "Total"]]
    rows += [["Lima", 11, 21, 31, 63], ["Ica", 2, 4, 6, 12]]
    values = [
        (rows[r - 1]["ABCD".index(c)], f"Data!{c}{r}") for c in "CD" for r in (2, 3)
    ]

    text = check(
        rows,
        *values,
        discarded=[
            Discard("Data", "A1:E1", "header"),
            Discard("Data", "A2:A3", "city"),
            Discard("Data", "B2", "a copy"),
            Discard("Data", "B3", "a copy"),
            Discard("Data", "E2:E3", "total"),
        ],
        totals=[Total("Data!E2", "Data!B2:D2"), Total("Data!E3", "Data!B3:D3")],
    )

    first, _, rest = text.lstrip().partition("\n")
    # The other one is about the months and the cities, which the table lost.
    assert first == (
        "! Some figures or labels may be wrong: review 2 warnings before using them."
    )
    assert rest.index("Please review") < rest.index("Numbers of the file")
    assert "column B ('Jan'), from B2: 2 numbers" in text
    assert '2  ! discarded as "a copy"  Data!B2:B3' in text
    assert 'Discarded texts: 7 cells, as "header", "city".' in text
    # It is in the numbers, and not twice.
    assert "The recipe discards numbers" not in text


def test_the_rest_of_the_warnings_are_not_something_to_review():
    text = check(
        [[1], [2]], (1, "Data!A1"), discarded=[Discard("Data", "A2", "a note")]
    )

    assert text.startswith(
        "\n✓ The checks passed. The recipe discards 1 number: read the reasons."
    )
    assert "Please review" not in text
    assert "Good to know\n  · The recipe declares no totals." in text
    assert '1  discarded as "a note"  Data!A2' in text


def test_numbers_and_dates_are_whole_in_a_narrow_window():
    row = {
        "first_text": Value("x" * 40, "Data!A1"),
        "a_date": Value(date(2024, 12, 31), "Data!A1"),
        "second_text": Value("y" * 40, "Data!A1"),
        "an_amount": Value(1234567.25, "Data!A1"),
    }
    book = make_book(make_sheet([["x"]]))
    checked = run_checks(book, Result([Table("t", [row])]))

    text = draw(lambda screen: screen.show_checked(checked), width=60)
    assert "2024-12-31" in text
    assert "1,234,567.25" in text
    assert "an_amount" in text

    # If the columns do not fit, the last ones are counted instead of cut.
    text = draw(lambda screen: screen.show_checked(checked), width=40)
    assert "2024-12-31" in text
    assert "1,234" not in text
    assert "… 1 more column\n" in text


def test_a_wrong_result():
    text = check([[1], [2]], (5, "Data!A1"))

    assert text.startswith("\n✗ Do not use these tables: 2 problems to correct.")
    assert "1  not in the tables, and the recipe does not say why  Data!A2" in text
    assert "✗ The value is not in the cells it cites." in text
    assert "'Data', A2: 2" in text
    assert "✗  Every value is in the cells it cites  Failed" in text
    assert "!  Totals add up                         Not checked: the recipe" in text


def test_texts_cannot_add_styles_or_control_the_terminal():
    bad = "[red]a[/red]\x1b[2J\n\u202eb"
    table = Table(bad, [{bad: Value(bad, "Data!A1")}])
    result = Result([table], [Discard("Data", "A2", bad)])
    book = make_book(make_sheet([[bad], [bad]], "Data"))
    book.sheets[0].name = "Data"
    checked = run_checks(book, result)

    book.sheets.append(make_sheet([[bad], [f"{bad}2"], *[["same"]] * 9], bad))
    book.sheets.append(make_sheet([[bad], [f"{bad}3"], *[["same"]] * 9], f"{bad}4"))

    def show(screen):
        screen.show_checked(checked)
        screen.show_summary(summarize(book), list_sheets(book), bad)
        screen.show_text(render(show_differences(book)))

    text = draw(show, width=200)

    assert "\x1b" not in text
    assert "\u202e" not in text
    assert "[red]a[/red]\\x1b[2J \\u202eb" in text


def test_a_terminal_with_few_characters():
    text = draw(
        lambda s: s.show_checked(
            run_checks(
                make_book(make_sheet([["ñandú"]])),
                Result([Table("t", [{"a": Value("ñandú", "Data!A1")}])]),
            )
        ),
        encoding="ascii",
    )

    assert "OK  Every value" in text
    assert "?and?" in text


# The commands.


@pytest.fixture
def files(tmp_path):
    file, recipe = tmp_path / "report.xlsx", tmp_path / "recipe.py"
    with xlsxwriter.Workbook(file) as workbook:
        workbook.add_worksheet().write("A1", "Region")
    recipe.write_text(RECIPE)
    return str(file), str(recipe)


def test_the_commands_are_for_people_by_default(files):
    file, recipe = files

    def run(*arguments):
        result = CliRunner().invoke(app, arguments)
        assert result.exit_code == 0, result.output
        return result.stdout

    assert "First rows of Sheet1" in run("inspect", file)
    assert "Cells A1:A1" in run("inspect", file, "--sheet", "1")
    assert "Sheet1" in run("inspect", file, "--list-sheets")
    assert "✓ The checks found no problems. Nothing was saved" in run(
        "check", file, "--recipe", recipe
    )
    # Without line breaks in the path, even if it is longer than the terminal.
    saved = file.replace("report", "report_tidy")
    assert f"✓ Saved: {saved}\n" in run("convert", file, "--recipe", recipe)
    assert "✓" not in run("check", file, "--recipe", recipe, "--ai")


def test_the_end_says_if_some_figures_may_be_wrong(files):
    file, recipe = files
    with xlsxwriter.Workbook(file) as workbook:
        workbook.add_worksheet().write_column("A1", ["Region", -999, -999])
    with open(recipe, "w") as code:
        code.write(DOUBTFUL_RECIPE)

    def run(*arguments):
        result = CliRunner().invoke(app, [*arguments, file, "--recipe", recipe])
        assert result.exit_code == 0, result.output
        return result.stdout

    assert f"! {DOUBTS} Nothing was saved" in " ".join(run("check").split())
    saved = run("convert")
    assert f"! {DOUBTS}\n" in saved
    assert "✓ Saved" in saved
    assert f"Result: passed. {DOUBTS}\n" in run("check", "--ai")


def test_a_failure_is_clear(files):
    file, recipe = files
    with open(recipe, "w") as code:
        code.write(RECIPE.replace("Value(cell.text, cell)", "Value('Lima', cell)"))

    for command in ("check", "convert"):
        result = CliRunner().invoke(app, [command, file, "--recipe", recipe])
        assert result.exit_code == 1
        assert "✗ Failed." in result.stdout


def test_ai_and_json_do_not_go_together(files):
    result = CliRunner().invoke(app, ["inspect", files[0], "--ai", "--json"])

    assert result.exit_code == 1
    assert "not both" in result.stderr
