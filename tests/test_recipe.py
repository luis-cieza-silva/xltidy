import re
import subprocess
import sys
from pathlib import Path

import pytest
import xlsxwriter

from xltidy.book import Book, Cell, CellType, Range, Sheet, Visibility
from xltidy.coverage_check import check_coverage
from xltidy.detect import FileType
from xltidy.origin_check import check_origins
from xltidy.read import read_book
from xltidy.recipe import RecipeBook, RecipeError, Result, Value
from xltidy.totals_check import check_totals


def make_sheet(name, rows, position=1):
    """Build a sheet from rows of values, where None is an empty cell."""
    cells = {}
    for row, values in enumerate(rows, start=1):
        for column, value in enumerate(values, start=1):
            if value is not None:
                kind = CellType.TEXT if isinstance(value, str) else CellType.NUMBER
                cells[row, column] = Cell(row, column, value, kind)
    return Sheet(name, position, cells=cells)


def make_book(*sheets):
    return RecipeBook(Book("report.xlsx", FileType.XLSX, list(sheets)))


def test_the_recipe_in_the_readme_works(tmp_path):
    readme = Path(__file__).parent.parent / "README.md"
    [code] = re.findall(r"```python\n(.*?)```", readme.read_text("utf-8"), re.DOTALL)
    path = tmp_path / "report.xlsx"
    with xlsxwriter.Workbook(path) as workbook:
        sheet = workbook.add_worksheet("Population")
        sheet.write_row("A1", ["Region", 2023, 2024])
        sheet.write_row("A2", ["Lima", 10, 12])
        sheet.write_row("A3", ["Cusco", 5, 6])
        sheet.write_row("A4", ["Total", 15, 18])
        sheet.write("A5", "Source: made up")
    recipe = {}
    exec(code, recipe)

    result = recipe["transform"](RecipeBook(read_book(path)))

    [table] = result.tables
    assert table.columns == ["region", "year", "population"]
    assert [[value.value for value in row.values()] for row in table.rows] == [
        ["Lima", 2023, 10],
        ["Lima", 2024, 12],
        ["Cusco", 2023, 5],
        ["Cusco", 2024, 6],
    ]
    assert table.rows[3]["population"].origins == ("Population!C3",)
    assert [total.total for total in result.totals] == [
        "Population!B4",
        "Population!C4",
    ]
    assert Result.from_json(result.to_json()) == result
    report = check_origins(read_book(path), result)
    report.add(check_coverage(read_book(path), result).report)
    report.add(check_totals(read_book(path), result).report)
    assert report.passed and not report.warnings


def test_find_ignores_capital_letters_and_extra_spaces():
    book = make_book(make_sheet("Data", [["  PBI\n Global "], [2024]]))
    sheet = book.find_sheet("data")

    assert sheet.find("pbi global").origin == "Data!A1"
    assert sheet.find("PBI", match="start").origin == "Data!A1"
    assert sheet.find("glob", match="contains").origin == "Data!A1"
    assert sheet.find("2024").value == 2024


def test_find_never_chooses_silently():
    sheet = make_book(make_sheet("Data", [["Total", "Total"], ["Lima"]])).sheets[0]

    with pytest.raises(RecipeError, match=r"2 cells with the text 'Total': A1, B1"):
        sheet.find("Total")
    with pytest.raises(RecipeError, match="no cell with the text 'Cusco'"):
        sheet.find("Cusco")
    assert len(sheet.find_all("Total")) == 2
    assert sheet.find_all("Cusco") == []


def test_an_empty_search_is_an_error_in_the_recipe():
    sheet = make_book(make_sheet("Data", [["Lima"]])).sheets[0]

    with pytest.raises(ValueError, match="empty"):
        sheet.find(" ", match="contains")


def test_find_sheet():
    book = make_book(make_sheet("Table 1", [["a"]]), make_sheet("Table 2", [["b"]], 2))

    assert book.find_sheet("table 1").name == "Table 1"
    with pytest.raises(RecipeError, match="Several sheets match 'Table'"):
        book.find_sheet("Table", match="start")
    with pytest.raises(RecipeError, match="There are: 'Table 1', 'Table 2'"):
        book.find_sheet("Table 3")


def test_hidden_content_is_left_out_unless_the_recipe_asks():
    data = make_sheet("Data", [["Year", "Old", "New"], [2013, 1, 2], [2014, 3, 4]])
    data.hidden_rows = {2}
    data.hidden_columns = {2}
    secret = make_sheet("Secret", [["Year"]], 2)
    secret.visibility = Visibility.HIDDEN
    book = make_book(data, secret)
    sheet = book.sheets[0]

    assert [s.name for s in book.sheets] == ["Data"]
    assert [c.origin for c in sheet.cells] == [
        "Data!A1",
        "Data!C1",
        "Data!A3",
        "Data!C3",
    ]
    assert sheet.cell(2, "A") is None
    with pytest.raises(RecipeError, match="no cell"):
        sheet.find("Old")
    # It is not empty, so it must not pass as an empty value.
    with pytest.raises(RecipeError, match="Data!B3 is hidden"):
        sheet.value(3, "B")

    everything = book.with_hidden()
    assert [s.name for s in everything.sheets] == ["Data", "Secret"]
    assert everything.sheets[0].find("Old").origin == "Data!B1"
    assert [c.origin for s in everything.sheets for c in s.cells if c.hidden] == [
        *("Data!B1", "Data!A2", "Data!B2", "Data!C2", "Data!B3", "Secret!A1")
    ]


def test_cells_rows_and_columns():
    sheet = make_book(make_sheet("Data", [["a", None, "c"], [None, "b2"]])).sheets[0]

    assert [c.text for c in sheet.row(1)] == ["a", "c"]
    assert [c.text for c in sheet.column("B")] == ["b2"]
    assert sheet.row(9) == sheet.column(9) == []
    assert sheet.cell(1, "C") == sheet.cell(1, 3)
    assert sheet.cell(1, "B") is None
    assert sheet.value(1, "C") == Value("c", "Data!C1")
    assert sheet.value(1, "B") == Value(None, "Data!B1")


def test_merged_header_gives_its_value_to_every_column():
    source = make_sheet("Data", [["Group", None, None, "Other"]])
    source.merged = [Range(1, 1, 1, 3)]
    sheet = make_book(source).sheets[0]

    assert sheet.cell(1, 3) is None
    assert sheet.merged_cell(1, 3).text == "Group"
    assert sheet.merged_cell(1, 4).text == "Other"
    assert sheet.merged_cell(1, 5) is None


def test_values_from_the_name_of_the_sheet_and_the_file():
    book = make_book(make_sheet("2005", [["a"]]))

    assert Value(2005, book.sheets[0].name_origin).origins == ("sheet:2005",)
    assert Value("report", book.name_origin).origins == ("file:report.xlsx",)


def test_importing_the_module_does_not_load_code_that_calls_models():
    code = "import sys, xltidy.recipe; print(*sys.modules)"
    output = subprocess.run(
        [sys.executable, "-c", code], capture_output=True, text=True, check=True
    ).stdout.split()

    clients = {"anthropic", "openai", "litellm", "ollama", "httpx", "requests"}
    assert not clients & {module.split(".")[0] for module in output}
