"""The `xltidy` command."""

from pathlib import Path
from typing import Annotated, NoReturn

import typer

from xltidy.detect import FileType, detect_file_type, extension_disagrees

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
    file_type = detect_file_type(file)

    if file_type is FileType.UNKNOWN:
        _fail(
            f"{file.name} is not a file type xltidy recognizes. "
            "It may be empty, damaged, password-protected or in another format."
        )
    if extension_disagrees(file, file_type):
        typer.echo(
            f"Warning: {file.name} has the extension {file.suffix}, "
            f"but its content is {file_type}.",
            err=True,
        )
    if file_type not in (FileType.XLSX, FileType.XLS):
        _fail(f"{file.name} is a file of type {file_type}, which is not supported yet.")

    # Fail on purpose: exit code 0 would tell an agent that the file was read.
    _fail(f"{file.name} is an {file_type} file, but inspect is not implemented yet.")


def _fail(message: str) -> NoReturn:
    typer.echo(f"Error: {message}", err=True)
    raise typer.Exit(code=1)
