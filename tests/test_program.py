"""The program that runs a recipe, with recipes written here."""

import json

import pytest

from xltidy._program import answer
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
        ("Value(1, None)", "invalid_result", "sheet.cell gives None"),
        ("Value(1, None)", "invalid_result", "recipe.py, line 3: Value(1, None)"),
        ("return Result([])", "invalid_result", "no tables"),
        ("raise MemoryError", "no_memory", ""),
    ],
)
def test_failures(folder, xlsx_file, body, status, message):
    recipe = (
        f"from xltidy.recipe import Result, Value\ndef transform(book):\n    {body}\n"
    )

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
        ("```python\nx = 1\n```", "crashed", "That line is Markdown and not Python"),
        ("def transform(book):\n    pass\n```\n", "crashed", "line 3\n    ```\n"),
        ("def transform(book):\n    pass\n```\n", "crashed", "Markdown and not"),
    ],
)
def test_recipes_that_cannot_be_loaded(folder, xlsx_file, recipe, status, message):
    outcome, _ = run(folder, recipe, xlsx_file)

    assert outcome["status"] == status
    assert message in outcome["message"]


def test_an_invalid_result_says_every_line_that_led_to_it(folder, xlsx_file):
    recipe = (
        "from xltidy.recipe import Total\n"
        "def add(cell):\n"
        "    return Total(cell, [cell])\n"
        "def transform(book):\n"
        "    add(book.sheets[0].cell(500, 1))\n"
    )

    outcome, _ = run(folder, recipe, xlsx_file)

    assert outcome["message"].split("\n")[1:] == [
        "  recipe.py, line 3: return Total(cell, [cell])",
        "  called from line 5: add(book.sheets[0].cell(500, 1))",
    ]


@pytest.mark.parametrize("ending", ["1 / 0", "return Result([])", "return VALID"])
def test_what_the_recipe_prints_is_kept(folder, xlsx_file, ending):
    valid = 'VALID = Result([Table("t", [{"a": Value("Region", "Data!A3")}])])'
    recipe = (
        "from xltidy.recipe import Result, Table, Value\n"
        f"print('loading')\n{valid}\n"
        f"def transform(book):\n    print('row', 3)\n    {ending}\n"
    )

    outcome, _ = run(folder, recipe, xlsx_file)

    assert outcome["printed"] == "loading\nrow 3\n"


def test_what_the_recipe_prints_has_a_limit(folder, xlsx_file):
    recipe = (
        "def transform(book):\n    for _ in range(9):\n        print('x' * 9_000)\n"
    )

    outcome, _ = run(folder, recipe, xlsx_file)

    assert len(outcome["printed"]) == 20_000


def test_unreadable_workbook_is_named(folder, tmp_path):
    empty = tmp_path / "empty.xlsx"
    empty.touch()

    outcome, _ = run(folder, RECIPE, empty)

    assert outcome["status"] == "unreadable"
    assert outcome["message"].startswith("my report.xlsx is not a file type")
