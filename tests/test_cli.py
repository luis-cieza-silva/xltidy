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


def test_inspect_fails_while_it_is_not_implemented(tmp_path):
    file = tmp_path / "report.xlsx"
    file.touch()

    result = runner.invoke(app, ["inspect", str(file)])

    assert result.exit_code == 1
    assert "not implemented" in result.stderr
    assert result.stdout == ""


def test_inspect_rejects_a_missing_file():
    result = runner.invoke(app, ["inspect", "missing.xlsx"])

    assert result.exit_code == 2
    assert "does not exist" in result.stderr
    assert "Traceback" not in result.output
