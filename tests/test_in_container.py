"""The program of the container, tested without Docker with recipes written here."""

import json

import pytest

from xltidy._in_container import answer
from xltidy.recipe import Result

RECIPE = """
from xltidy.recipe import Result, Table, Value

def transform(book):
    cell = book.sheets[0].find("Region")
    row = {"text": Value(cell.text, cell), "file": Value(book.name, book.name_origin)}
    return Result([Table("data", [row])])
"""


def run(tmp_path, recipe, workbook):
    output = answer("my report.xlsx", recipe.encode(), workbook.read_bytes(), tmp_path)
    first_line, _, content = output.partition(b"\n")
    return json.loads(first_line), content.decode()


@pytest.fixture
def folder(tmp_path):
    path = tmp_path / "work"
    path.mkdir()
    return path


def test_valid_recipe(folder, xlsx_file):
    outcome, content = run(folder, RECIPE, xlsx_file)

    assert outcome == {"status": "ok"}
    [row] = Result.from_json(content).tables[0].rows
    assert row["text"].value == "Region"
    assert row["file"].origins == ("file:my report.xlsx",)


@pytest.mark.parametrize(
    ("body", "status", "message"),
    [
        ("book.find_sheet('Other')", "unexpected_file", "no visible sheet 'Other'"),
        ("1 / 0", "crashed", "line 3, in transform"),
        ("exit(0)", "crashed", "SystemExit"),
        ("return 5", "invalid_result", "returned int instead of a Result"),
        ("return Result([])", "invalid_result", "no tables"),
        ("raise MemoryError", "no_memory", ""),
    ],
)
def test_failures(folder, xlsx_file, body, status, message):
    recipe = f"from xltidy.recipe import Result\ndef transform(book):\n    {body}\n"

    outcome, content = run(folder, recipe, xlsx_file)

    assert outcome["status"] == status
    assert message in outcome["message"]
    assert str(folder) not in outcome["message"]
    assert content == ""


@pytest.mark.parametrize(
    ("recipe", "status", "message"),
    [
        ("x = 1", "invalid_result", "no function named transform"),
        ("def transform(book:", "crashed", "SyntaxError"),
        ("import something_missing", "crashed", "something_missing"),
    ],
)
def test_recipes_that_cannot_be_loaded(folder, xlsx_file, recipe, status, message):
    outcome, _ = run(folder, recipe, xlsx_file)

    assert outcome["status"] == status
    assert message in outcome["message"]


def test_unreadable_workbook_is_named(folder, tmp_path):
    empty = tmp_path / "empty.xlsx"
    empty.touch()

    outcome, _ = run(folder, RECIPE, empty)

    assert outcome["status"] == "unreadable"
    assert outcome["message"].startswith("my report.xlsx is not a file type")
