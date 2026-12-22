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


def test_inspect_names_the_type_but_fails_while_it_is_not_implemented(xlsx_file):
    result = runner.invoke(app, ["inspect", str(xlsx_file)])

    assert result.exit_code == 1
    assert "is an .xlsx file" in result.stderr
    assert "not implemented" in result.stderr
    assert "Warning" not in result.stderr
    assert result.stdout == ""


def test_inspect_warns_when_the_extension_is_wrong(xlsx_file):
    file = xlsx_file.rename(xlsx_file.with_suffix(".xls"))

    result = runner.invoke(app, ["inspect", str(file)])

    assert "Warning" in result.stderr
    assert "extension .xls, but its content is .xlsx" in result.stderr


def test_inspect_rejects_html_with_an_excel_name(tmp_path):
    file = tmp_path / "report.xls"
    file.write_text("<table><tr><td>1</td></tr></table>")

    result = runner.invoke(app, ["inspect", str(file)])

    assert result.exit_code == 1
    assert "its content is HTML" in result.stderr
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
