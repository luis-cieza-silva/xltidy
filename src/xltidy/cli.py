"""The `xltidy` command."""

import json
from pathlib import Path
from typing import Annotated

import typer

from xltidy.book import ReadError
from xltidy.checks import DOUBTS, Checked, run_checks
from xltidy.compare import EXTENSIONS, compare_files, find_files
from xltidy.compare_view import as_data, tell
from xltidy.compare_view import render as render_comparison
from xltidy.human import Screen
from xltidy.inspection import (
    DEFAULT_CELL_LIMIT,
    RequestError,
    list_sheets,
    render,
    show_cells,
    show_differences,
    summarize,
)
from xltidy.read import read_book
from xltidy.result import InvalidResultError
from xltidy.runner import RunError, run_recipe
from xltidy.save import Format, SaveError, find_targets, refuse_existing, save

app = typer.Typer(no_args_is_help=True)

# An empty metavar hides "<bool>", which looks as if the option needed a value.
_FLAG = ""
_File = Annotated[
    Path,
    typer.Argument(exists=True, dir_okay=False, help="The Excel file: .xlsx or .xls."),
]
_ForAI = Annotated[
    bool,
    typer.Option(
        "--ai",
        metavar=_FLAG,
        help="Print compact text with exact values, for an AI agent. Without it, the "
        "output is for people.",
    ),
]


@app.callback(
    epilog="""How to use it:

  1. See what the file has:   xltidy inspect report.xlsx
  2. Write a recipe, or ask an AI agent for it.
  3. Test the recipe:         xltidy check report.xlsx --recipe recipe.py
  4. Save the tables:         xltidy convert report.xlsx --recipe recipe.py

To know which files of a folder changed their form, use the command compare.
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
            f"By default it is {DEFAULT_CELL_LIMIT:,}, or fewer if they are long.",
        ),
    ] = None,
    all_numbers: Annotated[
        bool,
        typer.Option(
            "--all-numbers",
            metavar=_FLAG,
            help="With --ai, show every number of a sheet or range. Without it, a long "
            "run of numbers in a row shows only the first and the last one.",
        ),
    ] = False,
    only_sheets: Annotated[
        bool,
        typer.Option(
            "--list-sheets",
            metavar=_FLAG,
            help="Show only how many sheets it has and which.",
        ),
    ] = False,
    differences: Annotated[
        bool,
        typer.Option(
            "--differences",
            metavar=_FLAG,
            help="Show only what changes in the sheets that have the layout of "
            "another one. Add --sheet to see only one.",
        ),
    ] = False,
    for_ai: _ForAI = False,
    as_json: Annotated[
        bool, typer.Option("--json", metavar=_FLAG, help="Print JSON, for programs.")
    ] = False,
) -> None:
    """Show what an Excel file contains.

    Without options, show the list of sheets and the first rows of one.
    """
    has_cell_options = all_numbers or any(
        option is not None for option in (sheet, cell_range, limit)
    )
    try:
        if only_sheets and has_cell_options:
            raise RequestError(
                "--list-sheets cannot be used with --sheet, --range, --limit or "
                "--all-numbers."
            )
        if differences and (
            only_sheets or cell_range is not None or limit or all_numbers
        ):
            raise RequestError(
                "--differences cannot be used with --list-sheets, --range, --limit or "
                "--all-numbers."
            )
        if for_ai and as_json:
            raise RequestError("Use --ai or --json, not both.")
        book = read_book(file)
        if only_sheets:
            result = list_sheets(book)
        elif differences:
            result = show_differences(book, sheet)
        elif not has_cell_options:
            result = summarize(book)
        else:
            # People see a table, and programs need every value.
            short = for_ai and not all_numbers
            result = show_cells(book, sheet, cell_range, limit, short_numbers=short)
    except (ReadError, RequestError) as error:
        typer.echo(f"Error: {error}", err=True)
        raise typer.Exit(code=1) from error
    if as_json:
        typer.echo(json.dumps(result, ensure_ascii=False))
    elif for_ai:
        typer.echo(render(result))
    elif only_sheets:
        Screen().show_sheets(result)
    elif differences:
        Screen().show_text(render(result))
    elif has_cell_options:
        Screen().show_sheet(result)
    else:
        Screen().show_summary(result, list_sheets(book), str(file))


@app.command(
    epilog="""Examples:

  xltidy compare reports/
  xltidy compare 2023.xlsx 2024.xlsx
  xltidy compare reports/ --ai

The exit code is 0 if all have the same form, 1 if something changed, and 2 if a file
could not be compared."""
)
def compare(
    paths: Annotated[
        list[Path],
        typer.Argument(
            exists=True,
            metavar="<folder or files>",
            help="A folder with Excel files, or two or more files.",
        ),
    ],
    for_ai: _ForAI = False,
    as_json: Annotated[
        bool, typer.Option("--json", metavar=_FLAG, help="Print JSON, for programs.")
    ] = False,
) -> None:
    """Say which Excel files changed their form, and what changed.

    The form is where each column is and its name, the unit and the sheets. New
    figures, dates, notes and rows are not a change.
    """
    files = find_files(paths)
    error = None
    if for_ai and as_json:
        error = "Use --ai or --json, not both."
    elif len(files) < 2:
        found = "is only one Excel file" if files else "are no Excel files"
        kinds = ", ".join(sorted(EXTENSIONS))
        error = f"There {found} to compare ({kinds}). It needs two or more."
    if error:
        typer.echo(f"Error: {error}", err=True)
        raise typer.Exit(code=2)
    comparison = compare_files(files)
    if as_json:
        typer.echo(json.dumps(as_data(comparison), ensure_ascii=False))
    elif for_ai:
        typer.echo(render_comparison(comparison))
    else:
        Screen().show_lines(tell(comparison))
    if comparison.problems:
        raise typer.Exit(code=2)
    if comparison.has_changes:
        raise typer.Exit(code=1)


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
def check(
    file: _File, recipe: _Recipe, docker: _Docker = False, for_ai: _ForAI = False
) -> None:
    """Test a recipe on an Excel file, without saving anything.

    A recipe is a Python file that says how to turn an Excel file into tables.
    You can write it or ask an AI agent for it. The README has an example.

    This command runs the recipe and checks three things: that every value of
    the tables is in the cell it came from, that no content of the file was
    left out, and that the totals add up. At the end it says what failed.

    To save the tables, use xltidy convert.
    """
    checked = _run(file, recipe, docker)
    _show(checked, for_ai)
    if not checked.report.passed:
        _end(False, "Failed. Do not use these tables.", for_ai)
        raise typer.Exit(code=1)
    message = f"{checked.summary} Nothing was saved: use xltidy convert to save it."
    _end(True, message, for_ai, has_doubts=checked.report.has_doubts)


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
    for_ai: _ForAI = False,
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
        for_excel = output_format is Format.XLSX
        checked = _run(file, recipe, docker, for_excel=for_excel)
        _show(checked, for_ai)
        if not checked.report.passed:
            _end(False, "Failed. Nothing was saved.", for_ai)
            raise typer.Exit(code=1)
        saved = save(
            file,
            checked.result,
            checked.report,
            format=output_format,
            with_summary=not no_summary,
            overwrite=overwrite,
        )
    except SaveError as error:
        typer.echo(f"Error: {error}\nNothing was saved.", err=True)
        raise typer.Exit(code=1) from error
    if checked.report.has_doubts:
        _end(True, DOUBTS, for_ai, has_doubts=True)
    for path in saved:
        _end(True, f"Saved: {path}", for_ai)


def _run(file: Path, recipe: Path, docker: bool, *, for_excel: bool = True) -> Checked:
    """Run the recipe and check its result."""
    try:
        result = run_recipe(
            file,
            recipe,
            use_docker=docker,
            notify=lambda message: typer.echo(message, err=True),
        )
        return run_checks(read_book(file), result, for_excel=for_excel)
    except (ReadError, RunError, InvalidResultError) as error:
        typer.echo(f"Error: {error}", err=True)
        raise typer.Exit(code=1) from error


def _show(checked: Checked, for_ai: bool) -> None:
    if for_ai:
        typer.echo(checked.render())
    else:
        typer.echo()
        Screen().show_checked(checked)


def _end(passed: bool, message: str, for_ai: bool, *, has_doubts: bool = False) -> None:
    if for_ai:
        typer.echo(message)
    else:
        Screen().show_end(passed, message, has_doubts=has_doubts)
