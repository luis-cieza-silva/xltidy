from typer.testing import CliRunner

from xltidy.cli import app

runner = CliRunner()


def test_help_describes_the_program():
    result = runner.invoke(app, ["--help"])

    assert result.exit_code == 0
    assert "tidy tables" in result.output
