"""The `xltidy` command."""

import json
from pathlib import Path
from typing import Annotated

import typer

from xltidy.book import ReadError
from xltidy.inspection import (
    DEFAULT_CELL_LIMIT,
    RequestError,
    render,
    show_cells,
    summarize,
)
from xltidy.read import read_book

app = typer.Typer(no_args_is_help=True)


@app.callback()
def main() -> None:
    """Turn hard-to-read Excel files into tidy tables."""


@app.command()
def inspect(
    file: Annotated[
        Path, typer.Argument(exists=True, dir_okay=False, help="Excel file to read.")
    ],
    sheet: Annotated[
        str | None, typer.Option(help="Show the cells of this sheet.")
    ] = None,
    cell_range: Annotated[
        str | None,
        typer.Option("--range", help="Show only these cells, such as A1:F40."),
    ] = None,
    limit: Annotated[
        int | None,
        typer.Option(
            min=1,
            help="Most cells to show in a sheet or range. "
            f"It is {DEFAULT_CELL_LIMIT} by default.",
        ),
    ] = None,
    as_json: Annotated[
        bool, typer.Option("--json", help="Print JSON instead of text.")
    ] = False,
) -> None:
    """Show what an Excel file contains.

    Without options, print a summary of every sheet with a sample of its cells.
    """
    try:
        book = read_book(file)
        if sheet is None and cell_range is None and limit is None:
            result = summarize(book)
        else:
            result = show_cells(book, sheet, cell_range, limit or DEFAULT_CELL_LIMIT)
    except (ReadError, RequestError) as error:
        typer.echo(f"Error: {error}", err=True)
        raise typer.Exit(code=1) from error
    typer.echo(json.dumps(result, ensure_ascii=False) if as_json else render(result))
