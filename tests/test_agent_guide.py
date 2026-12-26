"""The guide for agents must say what the code does."""

import ast
import re
from pathlib import Path

import pytest
import typer
import xlsxwriter

import xltidy
import xltidy.recipe
from xltidy.checks import run_checks
from xltidy.cli import app
from xltidy.read import read_book
from xltidy.recipe import RecipeBook, RecipeCell, RecipeSheet
from xltidy.review import review_recipe

ROOT = Path(__file__).parent.parent
GUIDE = (ROOT / "AGENT_GUIDE.md").read_text("utf-8")
[EXAMPLE] = re.findall(r"```python\n(.*?)```", GUIDE, re.DOTALL)


def read_table(first_line):
    """Return the rows of the table of the guide that starts with that line."""
    lines = GUIDE[GUIDE.index(first_line) :].split("\n\n")[0].splitlines()
    return [[c.strip() for c in line.strip("|").split("|")] for line in lines[2:]]


def test_the_example_passes_without_warnings(tmp_path):
    path = tmp_path / "report.xlsx"
    with xlsxwriter.Workbook(path) as workbook:
        sheet = workbook.add_worksheet("Sales")
        indented = workbook.add_format({"indent": 1})
        # The same cells that the guide shows.
        for number, label, *figures in read_table("| | A | B | C |"):
            row = int(number) - 1
            text = label.removesuffix(" (indent 1)")
            sheet.write(row, 0, text, indented if text != label else None)
            for column, figure in enumerate(figures, start=1):
                if figure:
                    value = int(figure) if figure.isdigit() else figure
                    sheet.write(row, column, value)
    recipe = {}
    exec(EXAMPLE, recipe)

    book = read_book(path)
    result = recipe["transform"](RecipeBook(book))
    report = run_checks(book, result).report

    assert report.passed and not report.warnings
    # The result is also the one that the guide shows.
    [table] = result.tables
    header = "| region | store | year | status | unit | sales |"
    assert header == f"| {' | '.join(table.rows[0])} |"
    assert [
        ["" if v.value is None else str(v.value) for v in row.values()]
        for row in table.rows
    ] == read_table(header)
    assert len(table.rows) == 6 and len(result.totals) == 6
    assert not review_recipe(EXAMPLE.encode())


@pytest.mark.parametrize(
    ("name", "kind"),
    [("book", RecipeBook), ("sheet", RecipeSheet), ("cell", RecipeCell)],
)
def test_the_guide_has_everything_that_a_recipe_receives(name, kind):
    members = {m for m in dir(kind) if not m.startswith("_")}
    # They are set when the object is created, or explained in another way.
    members = members - {"sheet", "source"} | ({"sheets"} if name == "book" else set())
    explained = set(re.findall(rf"`{name}\.(\w+)", GUIDE))
    assert members <= explained
    assert explained <= members | {"source"}


def test_the_guide_has_everything_that_a_recipe_returns():
    received = {"RecipeBook", "RecipeCell", "RecipeSheet", "InvalidResultError"}
    for name in set(xltidy.recipe.__all__) - received:
        assert f"{name}(" in GUIDE


def test_the_options_of_the_guide_exist():
    options = {
        option
        for command in typer.main.get_command(app).commands.values()
        for parameter in command.params
        for option in parameter.opts
    }
    named = set(re.findall(r"(?<![\w-])--[a-z][a-z-]*", GUIDE))
    assert len(named) > 5
    assert named <= options


def test_the_messages_of_the_guide_exist():
    texts = [
        node.value
        for path in Path(xltidy.__file__).parent.glob("*.py")
        for node in ast.walk(ast.parse(path.read_text("utf-8")))
        if isinstance(node, ast.Constant) and isinstance(node.value, str)
    ]
    rows = read_table("| Message |") + read_table("| Warning |")
    messages = [m for row in rows for m in re.findall(r"`([^`]+)`", row[0])]
    assert len(messages) > 12
    for message in [*messages, "Result: passed"]:
        assert any(message in text for text in texts), message
