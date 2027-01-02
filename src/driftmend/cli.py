"""The `drm` command, also called `driftmend`."""

import json
from pathlib import Path
from typing import Annotated

import typer

import driftmend
from driftmend.book import ReadError
from driftmend.check import TIMEOUT, Verdict, check_script
from driftmend.check_view import as_data as check_as_data
from driftmend.check_view import render as render_check
from driftmend.compare import EXTENSIONS, compare_files, find_files
from driftmend.compare_view import as_data
from driftmend.compare_view import render as render_comparison
from driftmend.delivery import StateError, run_script
from driftmend.delivery import accept as accept_table
from driftmend.delivery import confirm as confirm_repair
from driftmend.delivery import undo as undo_repair
from driftmend.explain_change import explain_comparison
from driftmend.explain_run import explain_check, explain_history, explain_run
from driftmend.human import Screen
from driftmend.inspection import (
    DEFAULT_CELL_LIMIT,
    RequestError,
    list_sheets,
    render,
    show_cells,
    show_differences,
    summarize,
)
from driftmend.outcome import Outcome, Run, read_record
from driftmend.read import read_book
from driftmend.run_view import as_data as run_as_data
from driftmend.run_view import render as render_run
from driftmend.state import State

app = typer.Typer(no_args_is_help=True)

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


_Script = Annotated[
    Path,
    typer.Argument(exists=True, dir_okay=False, help="The Python script: .py."),
]
_StateFolder = Annotated[
    Path | None,
    typer.Option(
        "--state",
        file_okay=False,
        help="The folder where run keeps its files. Without it, .driftmend next to the "
        "script.",
    ),
]
_AsJson = Annotated[
    bool, typer.Option("--json", metavar=_FLAG, help="Print JSON, for programs.")
]


def _show_version(is_asked: bool) -> None:
    if is_asked:
        typer.echo(f"driftmend {driftmend.__version__}")
        raise typer.Exit


@app.callback(
    epilog="""How to use it:

  1. See what a file has:              drm inspect report.xlsx
  2. See what changed between files:   drm compare 2023.xlsx 2024.xlsx
  3. See if it affects your script:

     drm check transform.py --before 2023.xlsx --after 2024.xlsx

  4. Get the table, only if it can be trusted:

     drm run transform.py 2024.xlsx --out table.csv

  5. If it stopped, read what it says: use run --fix, confirm or accept.

An AI agent should add --ai, and ask the user before it uses confirm or accept.

To see the options of a command: drm compare --help"""
)
def main(
    version: Annotated[
        bool,
        typer.Option(
            "--version",
            metavar=_FLAG,
            callback=_show_version,
            is_eager=True,
            help="Show which version is installed.",
        ),
    ] = False,
) -> None:
    """Find what changed in the Excel files that your scripts read."""


@app.command(
    epilog="""Examples:

  drm inspect report.xlsx
  drm inspect report.xlsx --list-sheets
  drm inspect report.xlsx --sheet "Table 1" --range A1:F40"""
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
        Screen().show_sheet(result, book)
    else:
        Screen().show_summary(book, str(file))


@app.command(
    epilog="""Examples:

  drm compare reports/
  drm compare 2023.xlsx 2024.xlsx
  drm compare reports/ --ai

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
        Screen().show_page(explain_comparison(comparison))
    if comparison.problems:
        raise typer.Exit(code=2)
    if comparison.has_changes:
        raise typer.Exit(code=1)


@app.command(
    epilog="""Examples:

  drm check transform.py --before 2023.xlsx --after 2024.xlsx

The script needs a function transform(path) that reads one Excel file with pandas and
returns a DataFrame. It has to do nothing else, because it runs many times. It runs in
this computer with your permissions, on copies of the files.

The exit code is 0 if the change does not affect the script, 1 if it does, and 2 if it
is not sure."""
)
def check(
    script: _Script,
    before: Annotated[
        Path,
        typer.Option(exists=True, dir_okay=False, help="A file that it reads well."),
    ],
    after: Annotated[
        Path, typer.Option(exists=True, dir_okay=False, help="The new file.")
    ],
    timeout: Annotated[
        int, typer.Option(min=1, help="Most seconds to wait for the script.")
    ] = TIMEOUT,
    for_ai: _ForAI = False,
    as_json: Annotated[
        bool, typer.Option("--json", metavar=_FLAG, help="Print JSON, for programs.")
    ] = False,
) -> None:
    """Say if what changed in a file affects your script, and in which lines.

    It changes neither the files nor the script, and saves nothing.
    """
    if for_ai and as_json:
        typer.echo("Error: Use --ai or --json, not both.", err=True)
        raise typer.Exit(code=2)
    result = check_script(script, before, after, timeout=timeout)
    if as_json:
        typer.echo(json.dumps(check_as_data(result), ensure_ascii=False))
    elif for_ai:
        typer.echo(render_check(result))
    else:
        Screen().show_page(explain_check(result, script.name, after.name))
    if result.verdict is not Verdict.NOT_AFFECTED:
        raise typer.Exit(code=1 if result.verdict is Verdict.AFFECTED else 2)


@app.command(
    epilog="""Examples:

  drm run transform.py 2024.xlsx --out table.csv
  drm run transform.py 2024.xlsx --out table.csv --earlier reports/

In a cron, load the table only if it was delivered:

  drm run transform.py new.xlsx --out table.csv && python load.py

The exit code is 0 if the table was delivered, 1 if it stopped because the table would
be wrong, and 2 if it is not sure. The script needs the same as for check."""
)
def run(
    script: _Script,
    file: _File,
    out: Annotated[Path, typer.Option(help="Where to write the table: .csv.")],
    accept_doubts: Annotated[
        bool,
        typer.Option(
            "--accept-doubts",
            metavar=_FLAG,
            help="Deliver the table also if it is not sure. If it is sure that it is "
            "wrong, it always stops.",
        ),
    ] = False,
    fix: Annotated[
        bool,
        typer.Option(
            "--fix",
            metavar=_FLAG,
            help="Repair the script if all that changed is clear. The repair is tested "
            "with a file of each form of before. Use undo to go back.",
        ),
    ] = False,
    earlier: Annotated[
        Path | None,
        typer.Option(
            exists=True,
            file_okay=False,
            help="A folder with files of before that the script reads well. One of "
            "each form is kept, to test the script with them each time.",
        ),
    ] = None,
    state: _StateFolder = None,
    timeout: Annotated[
        int, typer.Option(min=1, help="Most seconds to wait for the script.")
    ] = TIMEOUT,
    for_ai: _ForAI = False,
    as_json: _AsJson = False,
) -> None:
    """Deliver the table of a script, or stop if the file changed and it would be wrong.

    If it stops, the table of before stays as it was. It changes the script only with
    --fix.
    """
    try:
        if for_ai and as_json:
            raise StateError("Use --ai or --json, not both.")
        result = run_script(
            script,
            file,
            out,
            accept_doubts=accept_doubts,
            fix=fix,
            earlier=earlier,
            root=state,
            timeout=timeout,
        )
    except StateError as error:
        typer.echo(f"Error: {error}", err=True)
        raise typer.Exit(code=2) from error
    _show_run(result, for_ai, as_json)
    if result.outcome is Outcome.STOPPED:
        is_wrong = result.broken or result.check.verdict is Verdict.AFFECTED
        raise typer.Exit(code=1 if is_wrong else 2)


@app.command(
    epilog="""Examples:

  drm accept transform.py"""
)
def accept(
    script: _Script,
    state: _StateFolder = None,
    for_ai: _ForAI = False,
    as_json: _AsJson = False,
) -> None:
    """Deliver the table that run stopped, after you reviewed it.

    Its file is a good one from then on, and the next ones are compared with it.
    """
    try:
        if for_ai and as_json:
            raise StateError("Use --ai or --json, not both.")
        result = accept_table(script, root=state)
    except StateError as error:
        typer.echo(f"Error: {error}", err=True)
        raise typer.Exit(code=1) from error
    _show_run(result, for_ai, as_json)


@app.command(
    epilog="""Examples:

  drm confirm transform.py"""
)
def confirm(
    script: _Script,
    state: _StateFolder = None,
    timeout: Annotated[
        int, typer.Option(min=1, help="Most seconds to wait for the script.")
    ] = TIMEOUT,
    for_ai: _ForAI = False,
    as_json: _AsJson = False,
) -> None:
    """Repair the script if the columns that run asked about are the same data.

    Read them first: if they are not, the table would be wrong. The repair is tested as
    with run --fix. Use undo to go back.
    """
    try:
        if for_ai and as_json:
            raise StateError("Use --ai or --json, not both.")
        result = confirm_repair(script, root=state, timeout=timeout)
    except StateError as error:
        typer.echo(f"Error: {error}", err=True)
        raise typer.Exit(code=1) from error
    _show_run(result, for_ai, as_json)
    if result.outcome is Outcome.STOPPED:
        raise typer.Exit(code=1)


@app.command(
    epilog="""Examples:

  drm undo transform.py"""
)
def undo(
    script: _Script,
    state: _StateFolder = None,
    for_ai: _ForAI = False,
    as_json: _AsJson = False,
) -> None:
    """Put back the script that was there before the last repair."""
    try:
        if for_ai and as_json:
            raise StateError("Use --ai or --json, not both.")
        result = undo_repair(script, root=state)
    except StateError as error:
        typer.echo(f"Error: {error}", err=True)
        raise typer.Exit(code=1) from error
    _show_run(result, for_ai, as_json)


@app.command(
    epilog="""Examples:

  drm history transform.py"""
)
def history(
    script: _Script, state: _StateFolder = None, as_json: _AsJson = False
) -> None:
    """List what run did each time, and why."""
    records = State(script, state).list_records()
    if as_json:
        typer.echo(json.dumps(records, ensure_ascii=False))
    else:
        Screen().show_page(explain_history(records))


@app.command(
    epilog="""Examples:

  drm show transform.py
  drm show transform.py 12"""
)
def show(
    script: _Script,
    number: Annotated[
        int | None,
        typer.Argument(help="The number of the run in history. Without it, the last."),
    ] = None,
    state: _StateFolder = None,
    for_ai: _ForAI = False,
    as_json: _AsJson = False,
) -> None:
    """Show all that was said in one run."""
    records = State(script, state).list_records()
    wanted = [r for r in records if number in (None, r["number"])]
    if not wanted:
        typer.echo("Error: There is no run with that number.", err=True)
        raise typer.Exit(code=1)
    record = wanted[-1]
    if as_json:
        typer.echo(json.dumps(record, ensure_ascii=False))
        return
    title = f"Run {record['number']}, {record.get('when', '')}"
    text = f"{title}\n\n{record.get('text', 'It did not finish.')}"
    if for_ai:
        typer.echo(text)
    elif run := read_record(record):
        Screen().show_text(title)
        Screen().show_page(explain_run(run))
    else:
        Screen().show_text(text)


def _show_run(result: Run, for_ai: bool, as_json: bool) -> None:
    if as_json:
        typer.echo(json.dumps(run_as_data(result), ensure_ascii=False))
    elif for_ai:
        typer.echo(render_run(result))
    else:
        Screen().show_page(explain_run(result))
