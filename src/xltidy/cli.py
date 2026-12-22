"""The `xltidy` command."""

from pathlib import Path
from typing import Annotated

import typer

app = typer.Typer(no_args_is_help=True)


@app.callback()
def main() -> None:
    """Turn hard-to-read Excel files into tidy tables."""


@app.command()
def inspect(
    file: Annotated[
        Path, typer.Argument(exists=True, dir_okay=False, help="Excel file to read.")
    ],
) -> None:
    """Show what an Excel file contains."""
    # Fail on purpose: exit code 0 would tell an agent that the file was read.
    typer.echo("inspect is not implemented yet", err=True)
    raise typer.Exit(code=1)
