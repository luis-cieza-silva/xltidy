"""The `xltidy` command."""

import json
from pathlib import Path
from typing import Annotated

import typer

from xltidy.book import ReadError
from xltidy.coverage_check import check_coverage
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
from xltidy.totals_check import check_totals

app = typer.Typer(no_args_is_help=True)

# An empty metavar hides "<bool>", which looks as if the option needed a value.
_FLAG = ""
_File = Annotated[
    Path,
    typer.Argument(exists=True, dir_okay=False, help="The Excel file: .xlsx or .xls."),
]


@app.callback(
    epilog="""How to use it:

  1. See what the file has:   xltidy inspect report.xlsx
  2. Write a recipe, or ask an AI agent for it.
  3. Test the recipe:         xltidy check report.xlsx --recipe recipe.py
  4. Save the tables:         xltidy convert report.xlsx --recipe recipe.py

To see the options of a command: xltidy check --help"""
)
def main() -> None:
    """Turn hard-to-read Excel files into tidy tables."""


@app.command(
    epilog="""Examples:

  xltidy inspect report.xlsx
  xltidy inspect report.xlsx --list-sheets
  xltidy inspect report.xlsx --sheet "Table 1" --range A1:F40"""
)
def inspect(
    file: _File,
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
            "--list-sheets",
            metavar=_FLAG,
            help="Show only how many sheets it has and which.",
        ),
    ] = False,
    as_json: Annotated[
        bool, typer.Option("--json", metavar=_FLAG, help="Print JSON instead of text.")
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


_Recipe = Annotated[
    Path,
    typer.Option(
        exists=True,
        dir_okay=False,
        metavar="<recipe.py>",
        help="The Python file that says how to turn the Excel file into tables.",
    ),
]
_Docker = Annotated[
    bool,
    typer.Option(
        "--docker",
        metavar=_FLAG,
        help="Run the recipe isolated from your computer. Use it if you do not trust "
        "the recipe or the Excel file. It needs Docker running; without this option, "
        "Docker is not needed.",
    ),
]
_USAGE = "--recipe <recipe.py> [OPTIONS]"


@app.command(
    options_metavar=_USAGE,
    epilog="""Examples:

  xltidy check report.xlsx --recipe recipe.py
  xltidy check report.xlsx --recipe recipe.py --docker""",
)
def check(file: _File, recipe: _Recipe, docker: _Docker = False) -> None:
    """Test a recipe on an Excel file, without saving anything.

    A recipe is a Python file that says how to turn an Excel file into tables.
    You can write it or ask an AI agent for it. The README has an example.

    This command runs the recipe and checks three things: that every value of
    the tables is in the cell it came from, that no content of the file was
    left out, and that the totals add up. At the end it says what failed.

    To save the tables, use xltidy convert.
    """
    _, report = _run_and_compare(file, recipe, docker)
    if not report.passed:
        typer.echo("Result: failed. Do not use these tables.")
        raise typer.Exit(code=1)
    _print_checks(report)
    typer.echo("Nothing was saved. To save the tables, use xltidy convert.")


@app.command(
    options_metavar=_USAGE,
    epilog="""Examples:

  xltidy convert report.xlsx --recipe recipe.py
  xltidy convert report.xlsx --recipe recipe.py --format csv
  xltidy convert report.xlsx --recipe recipe.py --overwrite --no-summary""",
)
def convert(
    file: _File,
    recipe: _Recipe,
    docker: _Docker = False,
    output_format: Annotated[
        Format,
        typer.Option(
            "--format",
            help="Type of file to save. With csv, there is one file per table.",
        ),
    ] = Format.XLSX,
    no_summary: Annotated[
        bool,
        typer.Option(
            "--no-summary",
            metavar=_FLAG,
            help="Leave out the last sheet, which says where the tables come from.",
        ),
    ] = False,
    overwrite: Annotated[
        bool,
        typer.Option(
            "--overwrite",
            metavar=_FLAG,
            help="Replace the saved file if it exists. Without it, xltidy stops.",
        ),
    ] = False,
) -> None:
    """Turn an Excel file into tables with a recipe, and save them.

    A recipe is a Python file that says how to turn an Excel file into tables.
    You can write it or ask an AI agent for it. The README has an example.

    This command does the same as xltidy check and, if nothing fails,
    saves report_tidy.xlsx next to report.xlsx. The original does not change.
    """
    try:
        if output_format is Format.XLSX and not overwrite:
            # The names of the other files depend on the result.
            refuse_existing(find_targets(file, output_format, []))
        result, report = _run_and_compare(file, recipe, docker)
        if not report.passed:
            typer.echo("Result: failed. Nothing was saved.")
            raise typer.Exit(code=1)
        _print_checks(report)
        saved = save(
            file,
            result,
            report,
            format=output_format,
            with_summary=not no_summary,
            overwrite=overwrite,
        )
    except SaveError as error:
        typer.echo(f"Error: {error}\nNothing was saved.", err=True)
        raise typer.Exit(code=1) from error
    for path in saved:
        typer.echo(f"Saved: {path}")


def _print_checks(report: Report) -> None:
    typer.echo("Result: passed.")
    for name, outcome in report.checks.items():
        typer.echo(f"  {name}. {outcome}.")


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

    count = sum(len(table.rows) * len(table.columns) for table in result.tables)
    typer.echo(f"\nComparing {count:,} values with the cells they cite:")
    report = check_origins(book, result)
    if details := report.render():
        typer.echo(details)

    typer.echo("\nLooking for content that the recipe left out:")
    coverage = check_coverage(book, result)
    for details in (coverage.render(), coverage.report.render()):
        if details:
            typer.echo(details)
    report.add(coverage.report)

    typer.echo("\nAdding up the parts of each total:")
    typer.echo(f"  Totals declared: {len(result.totals):,}")
    totals = check_totals(book, result)
    if details := totals.render():
        typer.echo(details)
    typer.echo()
    report.add(totals)
    return result, report
