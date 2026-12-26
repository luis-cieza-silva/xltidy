import json
import re
import shlex

import pytest
from openpyxl import Workbook
from typer.testing import CliRunner

from xltidy.cli import app

from .test_program import RECIPE

runner = CliRunner()


def read_help(*command):
    """Return the help without colors, which are always on in GitHub Actions."""
    result = runner.invoke(app, [*command, "--help"])
    assert result.exit_code == 0
    return re.sub(r"\x1b\[[0-9;]*m", "", result.output)


def test_help_describes_the_program():
    result = runner.invoke(app, ["--help"])

    assert result.exit_code == 0
    assert "tidy tables" in result.output


def test_help_lists_inspect():
    result = runner.invoke(app, ["--help"])

    assert "inspect" in result.output


@pytest.mark.parametrize("command", ["check", "convert"])
def test_help_explains_what_a_recipe_is(command):
    text = read_help(command)

    assert "A recipe is a Python file" in text
    assert f"xltidy {command} report.xlsx --recipe recipe.py" in text


@pytest.mark.parametrize("command", [None, "inspect", "check", "convert"])
def test_the_examples_in_the_help_are_valid(monkeypatch, tmp_path, xlsx_file, command):
    monkeypatch.chdir(tmp_path)
    # Without Docker, that example fails later, not because of how it is written.
    monkeypatch.setenv("PATH", "")
    (tmp_path / "recipe.py").write_text(RECIPE)
    text = read_help(command) if command else read_help()
    title = "Examples:" if command else "How to use it:"
    lines = text.partition(title)[2].splitlines()
    examples = [line[line.index("xltidy ") :] for line in lines if "xltidy " in line]

    assert len(examples) >= 2
    for example in examples:
        outcome = runner.invoke(app, shlex.split(example)[1:])
        # 2 is the exit code for a command that is not understood.
        assert outcome.exit_code != 2, (example, outcome.output)


def test_inspect_prints_a_summary(xlsx_file):
    result = runner.invoke(app, ["inspect", str(xlsx_file), "--ai"])

    assert result.exit_code == 0
    assert "report.xlsx (.xlsx), 1 sheet" in result.stdout
    assert 'A1 "Region"' in result.stdout
    assert result.stderr == ""


def test_inspect_warns_when_the_extension_is_wrong(xlsx_file):
    file = xlsx_file.rename(xlsx_file.with_suffix(".xls"))

    result = runner.invoke(app, ["inspect", str(file), "--ai"])

    assert result.exit_code == 0
    assert "Warning: The extension is .xls, but the content is .xlsx" in result.stdout


def test_inspect_json_is_valid_and_has_the_warnings(xlsx_file):
    file = xlsx_file.rename(xlsx_file.with_suffix(".xls"))

    result = runner.invoke(app, ["inspect", str(file), "--json"])

    data = json.loads(result.stdout)
    assert data["sheets"][0]["name"] == "Sheet1"
    assert "The extension is .xls" in data["warnings"][0]["message"]
    assert result.stderr == ""


@pytest.mark.parametrize(
    "option", [["--range", "A1"], ["--sheet", "Sheet1"], ["--sheet", "-1"]]
)
def test_inspect_prints_cells(xls_file, option):
    result = runner.invoke(app, ["inspect", str(xls_file), "--ai", *option])

    assert result.exit_code == 0
    assert "Cells in A1:A1:" in result.stdout


@pytest.mark.parametrize(
    ("options", "message"),
    [
        (["--sheet", "Other"], "The file has 1: 'Sheet1'"),
        (["--range", "A1:"], "not a valid range"),
    ],
)
def test_inspect_errors_leave_the_output_empty(xlsx_file, options, message):
    result = runner.invoke(app, ["inspect", str(xlsx_file), "--json", *options])

    assert result.exit_code == 1
    assert result.stdout == ""
    assert message in result.stderr


@pytest.mark.parametrize(
    ("view", "is_short"),
    [
        (["--ai"], True),
        (["--ai", "--all-numbers"], False),
        (["--json"], False),
        ([], False),
    ],
)
def test_only_the_text_for_agents_leaves_out_numbers(tmp_path, view, is_short):
    workbook = Workbook()
    workbook.active.append(["North", 11, 22, 33, 44, 55])
    file = tmp_path / "report.xlsx"
    workbook.save(file)

    result = runner.invoke(app, ["inspect", str(file), "--sheet", "1", *view])

    assert result.exit_code == 0
    assert ("3 more numbers" in result.stdout) == is_short
    assert ("33" in result.stdout) != is_short
    assert "left_out" not in result.stdout.partition('"cells": ')[2]


def test_inspect_lists_the_sheets(xlsx_file):
    text = runner.invoke(app, ["inspect", str(xlsx_file), "--list-sheets", "--ai"])
    data = runner.invoke(app, ["inspect", str(xlsx_file), "--list-sheets", "--json"])

    assert "1 sheet" in text.stdout
    assert json.loads(data.stdout)["count"] == 1


@pytest.mark.parametrize("view", [[], ["--ai"], ["--json"]])
def test_inspect_prints_the_differences(tmp_path, view):
    workbook = Workbook()
    for name in ("North", "South"):
        sheet = workbook.active if name == "North" else workbook.create_sheet()
        sheet.title = name
        for row in range(1, 20):
            sheet.append([f"Store {row}", row])
        sheet["A1"] = f"Sales in the {name}"
    file = tmp_path / "report.xlsx"
    workbook.save(file)

    result = runner.invoke(app, ["inspect", str(file), "--differences", *view])

    assert result.exit_code == 0
    assert "Sales in the South" in result.stdout
    assert "Sales in the North" not in result.stdout


@pytest.mark.parametrize(
    "options",
    [
        ["--list-sheets", "--sheet", "1"],
        ["--list-sheets", "--differences"],
        ["--differences", "--range", "A1"],
        ["--differences", "--sheet", "1", "--limit", "5"],
        ["--differences", "--all-numbers"],
        ["--list-sheets", "--all-numbers"],
    ],
)
def test_inspect_does_not_ignore_options_that_do_not_go_together(xlsx_file, options):
    result = runner.invoke(app, ["inspect", str(xlsx_file), *options])

    assert result.exit_code == 1
    assert "cannot be used with" in result.stderr


def test_inspect_rejects_html_with_an_excel_name(tmp_path):
    file = tmp_path / "report.xls"
    file.write_text("<table><tr><td>1</td></tr></table>")

    result = runner.invoke(app, ["inspect", str(file)])

    assert result.exit_code == 1
    assert result.stdout == ""
    assert "type HTML, although its extension is .xls" in result.stderr
    assert "not supported yet" in result.stderr


def test_inspect_rejects_an_unknown_file(tmp_path):
    file = tmp_path / "report.xlsx"
    file.touch()

    result = runner.invoke(app, ["inspect", str(file)])

    assert result.exit_code == 1
    assert "not a file type xltidy recognizes" in result.stderr


def test_inspect_rejects_a_missing_file():
    result = runner.invoke(app, ["inspect", "missing.xlsx"])

    assert result.exit_code == 2
    assert "does not exist" in result.stderr
    assert "Traceback" not in result.output
