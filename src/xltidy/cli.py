"""The `xltidy` command."""

import json
from pathlib import Path
from typing import Annotated

import typer

from xltidy.book import ReadError
from xltidy.inspection import (
    DEFAULT_CELL_LIMIT,
    RequestError,
    list_sheets,
    render,
    show_cells,
    summarize,
)
from xltidy.read import read_book
from xltidy.sandbox import SandboxError, run_recipe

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
        str | None,
        typer.Option(
            help="Show the cells of one sheet, by name or by position: 1 or sheet1 "
            "is the first, and -1 or sheet-1 is the last."
        ),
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
    only_sheets: Annotated[
        bool,
        typer.Option(
            "--list-sheets", help="Show only how many sheets it has and which."
        ),
    ] = False,
    as_json: Annotated[
        bool, typer.Option("--json", help="Print JSON instead of text.")
    ] = False,
) -> None:
    """Show what an Excel file contains.

    Without options, print a summary of every sheet with a sample of its cells.
    """
    has_cell_options = any(option is not None for option in (sheet, cell_range, limit))
    try:
        if only_sheets and has_cell_options:
            raise RequestError(
                "--list-sheets cannot be used with --sheet, --range or --limit."
            )
        book = read_book(file)
        if only_sheets:
            result = list_sheets(book)
        elif not has_cell_options:
            result = summarize(book)
        else:
            result = show_cells(book, sheet, cell_range, limit or DEFAULT_CELL_LIMIT)
    except (ReadError, RequestError) as error:
        typer.echo(f"Error: {error}", err=True)
        raise typer.Exit(code=1) from error
    typer.echo(json.dumps(result, ensure_ascii=False) if as_json else render(result))


@app.command()
def check(
    file: Annotated[
        Path, typer.Argument(exists=True, dir_okay=False, help="Excel file to read.")
    ],
    recipe: Annotated[
        Path,
        typer.Option(exists=True, dir_okay=False, help="Recipe to run on the file."),
    ],
) -> None:
    """Run a recipe in Docker and report whether it works."""
    try:
        result = run_recipe(
            file, recipe, notify=lambda message: typer.echo(message, err=True)
        )
    except SandboxError as error:
        typer.echo(f"Error: {error}", err=True)
        raise typer.Exit(code=1) from error

    typer.echo("The recipe ran and its result is valid.")
    for table in result.tables:
        columns = ", ".join(table.columns)
        typer.echo(f"  Table {table.name!r}: {len(table.rows):,} rows ({columns})")
    typer.echo(f"  Discarded: {len(result.discarded)} ranges")
    typer.echo(f"  Totals declared: {len(result.totals)}")
    typer.echo("Warning: the values were not compared with the file yet.")
