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
from xltidy.origin_check import check_origins
from xltidy.read import read_book
from xltidy.report import Report, quote
from xltidy.result import Result
from xltidy.runner import RunError, run_recipe
from xltidy.save import Format, SaveError, find_targets, refuse_existing, save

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


_File = Annotated[
    Path, typer.Argument(exists=True, dir_okay=False, help="Excel file to read.")
]
_Recipe = Annotated[
    Path,
    typer.Option(exists=True, dir_okay=False, help="Recipe to run on the file."),
]
_Docker = Annotated[
    bool, typer.Option("--docker", help="Run the recipe isolated, in Docker.")
]


@app.command()
def check(file: _File, recipe: _Recipe, docker: _Docker = False) -> None:
    """Run a recipe and compare its values with the file, without saving anything."""
    _, report = _run_and_compare(file, recipe, docker)
    if not report.passed:
        typer.echo("Result: failed. Do not use these tables.")
        raise typer.Exit(code=1)
    typer.echo("Result: every value is in the cells it cites.")
    typer.echo("Nothing was saved. To save the tables, use xltidy convert.")


@app.command()
def convert(
    file: _File,
    recipe: _Recipe,
    docker: _Docker = False,
    output_format: Annotated[
        Format,
        typer.Option("--format", help="Type of file. CSV makes one file per table."),
    ] = Format.XLSX,
    summary: Annotated[
        bool,
        typer.Option(
            "--summary/--no-summary",
            help="Add a last sheet that says where the tables come from. Only in xlsx.",
        ),
    ] = True,
    overwrite: Annotated[
        bool, typer.Option("--overwrite", help="Replace the files if they exist.")
    ] = False,
) -> None:
    """Run a recipe, compare its values with the file and save the tables.

    They are saved next to the original file, and only if every value is right.
    """
    try:
        if output_format is Format.XLSX and not overwrite:
            # The names of the other files depend on the result.
            refuse_existing(find_targets(file, output_format, []))
        result, report = _run_and_compare(file, recipe, docker)
        if not report.passed:
            typer.echo("Result: failed. Nothing was saved.")
            raise typer.Exit(code=1)
        typer.echo("Result: every value is in the cells it cites.")
        typer.echo("Not checked: content that the recipe left out, and totals.")
        saved = save(
            file,
            result,
            report,
            format=output_format,
            with_summary=summary,
            overwrite=overwrite,
        )
    except SaveError as error:
        typer.echo(f"Error: {error}\nNothing was saved.", err=True)
        raise typer.Exit(code=1) from error
    for path in saved:
        typer.echo(f"Saved: {path}")


def _run_and_compare(file: Path, recipe: Path, docker: bool) -> tuple[Result, Report]:
    """Run the recipe and print what it returned and what the comparison found."""
    try:
        result = run_recipe(
            file,
            recipe,
            use_docker=docker,
            notify=lambda message: typer.echo(message, err=True),
        )
        book = read_book(file)
    except (ReadError, RunError) as error:
        typer.echo(f"Error: {error}", err=True)
        raise typer.Exit(code=1) from error

    typer.echo("The recipe ran and returned:")
    for table in result.tables:
        columns = ", ".join(quote(column) for column in table.columns)
        typer.echo(f"  Table {quote(table.name)}: {len(table.rows):,} rows ({columns})")
    typer.echo(f"  Discarded: {len(result.discarded)} ranges")
    typer.echo(f"  Totals declared: {len(result.totals)}")

    count = sum(len(table.rows) * len(table.columns) for table in result.tables)
    typer.echo(f"\nComparing {count:,} values with the cells they cite:")
    report = check_origins(book, result)
    if details := report.render():
        typer.echo(details)
    return result, report
