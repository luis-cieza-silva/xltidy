import io
from datetime import date, datetime

import pytest
import xlsxwriter
from rich.console import Console
from typer.testing import CliRunner

from driftmend.book import (
    Book,
    BookWarning,
    Cell,
    CellType,
    Visibility,
    WarningKind,
)
from driftmend.cli import app
from driftmend.detect import FileType
from driftmend.human import Screen
from driftmend.inspection import (
    list_sheets,
    render,
    show_cells,
    show_differences,
)

from .sheets import make_sheet


def draw(show, width=100, encoding="utf-8", **options):
    file = io.TextIOWrapper(io.BytesIO(), encoding=encoding, newline="")
    show(Screen(Console(file=file, width=width, highlight=False, **options)))
    file.flush()
    return file.buffer.getvalue().decode(encoding)


def make_book(*sheets):
    for position, sheet in enumerate(sheets, start=1):
        sheet.position = position
    return Book("report.xlsx", FileType.XLSX, list(sheets))


def draw_cells(rows, width=100, cells=None, **options):
    book = make_book(make_sheet(rows, **options))
    data = show_cells(book, None, cells)
    text = draw(lambda screen: screen.show_sheet(data, book), width)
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


def test_dates_are_written_without_an_empty_time():
    values = [date(2026, 8, 31), datetime(2026, 8, 31), datetime(2026, 8, 31, 9, 30)]
    sheet = make_sheet([[None], [None], [None], ["T00:00:00"]])
    for row, value in enumerate(values, start=1):
        sheet.cells[row, 1] = Cell(row, 1, value, CellType.DATE)

    book = make_book(sheet)
    text = draw(lambda s: s.show_sheet(show_cells(book, None, None), book))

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
    book = make_book(sheet)
    data = show_cells(book, None, None)

    assert f"  1  {shown:>3}\n" in draw(lambda screen: screen.show_sheet(data, book))


def draw_summary(book, width=100, path="report.xlsx", **options):
    text = draw(lambda screen: screen.show_summary(book, path), width, **options)
    return "\n".join(line.rstrip() for line in text.split("\n"))


def test_the_summary_says_what_each_part_is():
    book = make_book(*(make_sheet(ROWS + ROWS[2:], f"20{n}") for n in range(10, 60)))

    text = draw_summary(book, path="my report.xlsx")

    assert "report.xlsx: 50 sheets\nNothing to review\n  It does not check if" in text
    assert "Sheets in this file\n" in text
    assert "  2010 to 2059  50 sheets with the same layout\n" in text
    assert 'Example of the data: first rows of sheet "2010"\n' in text
    assert "1,258,549,981.34" in text
    assert "drm inspect 'my report.xlsx' --sheet 2010" in text


def test_the_summary_of_one_sheet():
    text = draw_summary(make_book(make_sheet(ROWS)))

    assert "report.xlsx: 1 sheet\n" in text
    assert "Sheets in this file\n  Data  10 cells\n" in text
    assert "Example of the data: first rows\n" in text


def test_only_some_groups_of_sheets_are_shown():
    sheets = [make_sheet([[f"{n} {k}"] for k in range(n)], f"S{n}") for n in range(30)]

    text = draw_summary(make_book(*sheets))

    assert "  S0   empty\n" in text
    assert "  … 18 more. Use --list-sheets to see all.\n" in text


def test_things_to_review_are_numbered_and_explained():
    rows = [["Region", 2023, 2024], ["Lima", 11, 22], ["Cusco", 33, 44]]
    secret = make_sheet([["draft"]], "Secret", visibility=Visibility.HIDDEN)
    book = make_book(make_sheet(rows, hidden_columns={2}), secret)
    book.warnings = [BookWarning("The file is odd.")]

    text = draw_summary(book)

    assert "2 things to review\n" in text
    assert "  1.  Part of the table is hidden in Excel\n" in text
    assert (
        '      Example         B1 of "Data" has 2023, and you do not see it\n' in text
    )
    assert "      Why it matters  A script reads the hidden cells too.\n" in text
    assert "  2.  The file is odd\n" in text
    assert "  Secret  1 cell, hidden\n" in text


def test_hidden_rows_between_the_data_are_counted():
    rows = [["Year", "Total", "Rest"], *([n, n, n] for n in range(1, 9))]
    book = make_book(make_sheet(rows, hidden_rows={3, 4, 5}))

    assert "  … 3 rows hidden in Excel\n" in draw_summary(book)


@pytest.mark.parametrize("width", [60, 80, 120])
def test_the_summary_fits_in_the_window(width):
    rows = [["A long title " * 9], *([f"name {n}", *range(20)] for n in range(9))]
    book = make_book(*(make_sheet(rows, f"A sheet {n}") for n in range(12)))
    cells = tuple(f"B{n}" for n in range(2, 9))
    book.warnings = [
        BookWarning("m", sheet.name, cells, WarningKind.EMPTY_ZERO)
        for sheet in book.sheets
    ]

    lines = draw_summary(book, width).splitlines()

    assert max(map(len, lines)) <= width


def test_all_the_sheets_can_be_listed():
    book = make_book(*(make_sheet(ROWS, f"S{n}") for n in range(60)))

    text = draw(lambda screen: screen.show_sheets(list_sheets(book)))

    assert "All the sheets in this file\n" in text
    assert "S59" in text


def test_texts_cannot_add_styles_or_control_the_terminal():
    bad = "[red]a[/red]\x1b[2J\n\u202eb"
    book = make_book(
        make_sheet([[bad], [f"{bad}2"], *[["same"]] * 9], bad),
        make_sheet([[bad], [f"{bad}3"], *[["same"]] * 9], f"{bad}4"),
    )

    def show(screen):
        screen.show_summary(book, bad)
        screen.show_sheets(list_sheets(book))
        screen.show_sheet(show_cells(book, "1", None), book)
        screen.show_text(render(show_differences(book)))

    text = draw(show, width=200)

    assert "\x1b" not in text
    assert "\u202e" not in text
    assert "[red]a[/red]\\x1b[2J \\u202eb" in text


def test_a_terminal_with_few_characters():
    book = make_book(make_sheet([["ñandú", 1], ["x" * 90, 2]]))
    data = show_cells(book, None, None)

    text = draw(lambda s: s.show_sheet(data, book), width=50, encoding="ascii")

    assert "?and?" in text
    assert "xxx. " in text


@pytest.fixture
def file(tmp_path):
    path = tmp_path / "report.xlsx"
    with xlsxwriter.Workbook(path) as workbook:
        workbook.add_worksheet().write("A1", "Region")
    return str(path)


def test_the_commands_are_for_people_by_default(file):
    def run(*arguments):
        result = CliRunner().invoke(app, arguments)
        assert result.exit_code == 0, result.output
        return result.stdout

    assert "Example of the data: first rows" in run("inspect", file)
    assert 'Cells of sheet "Sheet1", A1:A1' in run("inspect", file, "--sheet", "1")
    assert "Sheet1" in run("inspect", file, "--list-sheets")


def test_ai_and_json_do_not_go_together(file):
    result = CliRunner().invoke(app, ["inspect", file, "--ai", "--json"])

    assert result.exit_code == 1
    assert "not both" in result.stderr
