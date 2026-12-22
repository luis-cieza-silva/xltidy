import json

import pytest
from typer.testing import CliRunner

from xltidy.cli import app

runner = CliRunner()


def test_help_describes_the_program():
    result = runner.invoke(app, ["--help"])

    assert result.exit_code == 0
    assert "tidy tables" in result.output


def test_help_lists_inspect():
    result = runner.invoke(app, ["--help"])

    assert "inspect" in result.output


def test_inspect_prints_a_summary(xlsx_file):
    result = runner.invoke(app, ["inspect", str(xlsx_file)])

    assert result.exit_code == 0
    assert "report.xlsx (.xlsx), 1 sheet" in result.stdout
    assert 'A1 "Region"' in result.stdout
    assert result.stderr == ""


def test_inspect_warns_when_the_extension_is_wrong(xlsx_file):
    file = xlsx_file.rename(xlsx_file.with_suffix(".xls"))

    result = runner.invoke(app, ["inspect", str(file)])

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
    result = runner.invoke(app, ["inspect", str(xls_file), *option])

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


def test_inspect_lists_the_sheets(xlsx_file):
    text = runner.invoke(app, ["inspect", str(xlsx_file), "--list-sheets"])
    data = runner.invoke(app, ["inspect", str(xlsx_file), "--list-sheets", "--json"])

    assert "1 sheet" in text.stdout
    assert json.loads(data.stdout)["count"] == 1


def test_inspect_does_not_ignore_options_that_do_not_go_together(xlsx_file):
    result = runner.invoke(
        app, ["inspect", str(xlsx_file), "--list-sheets", "--sheet", "1"]
    )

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
