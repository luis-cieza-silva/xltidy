"""The commands of the benchmark: `uv run python -m benchmark --help`."""

from pathlib import Path
from typing import Annotated

import typer

from benchmark.compare import Comparison, Outcome, compare
from benchmark.expected import Expected, ExpectedError, hash_file
from xltidy.book import ReadError
from xltidy.checks import run_checks
from xltidy.read import read_book
from xltidy.report import quote
from xltidy.result import InvalidResultError
from xltidy.runner import RunError, run_recipe

app = typer.Typer(no_args_is_help=True, add_completion=False)

_File = Annotated[Path, typer.Argument(exists=True, dir_okay=False)]
_Recipe = Annotated[Path, typer.Option(exists=True, dir_okay=False)]
_Docker = Annotated[bool, typer.Option("--docker", help="Run the recipe isolated.")]

_NAMES = {
    Outcome.RIGHT: "Right",
    Outcome.REVIEW: "To review by a person",
    Outcome.MISSING_LABEL: "Without a label",
    Outcome.WRONG_LABEL: "With a wrong label",
    Outcome.SCALED: "Divided or multiplied",
    Outcome.WRONG_NUMBER: "With another number",
    Outcome.MISSING: "Not in the result",
}
_MAX_REVIEWS = 20


@app.callback()
def main() -> None:
    """Measure recipes against results that are known to be right."""


@app.command("save")
def save_expected(
    file: _File,
    recipe: _Recipe,
    to: Annotated[Path, typer.Option(help="The .json file to create.")],
    figures: Annotated[
        list[str],
        typer.Option(help="The column with the figures of a table: table.column."),
    ],
    unit: Annotated[
        list[str] | None,
        typer.Option(
            help="The unit of a table that has it only in the name of the column: "
            "table=US$."
        ),
    ] = None,
    docker: _Docker = False,
    overwrite: Annotated[bool, typer.Option("--overwrite")] = False,
) -> None:
    """Save the result of a recipe as the expected one."""
    if to.exists() and not overwrite:
        _fail(f"{to} already exists. Use --overwrite to replace it.")
    try:
        result = run_recipe(file, recipe, use_docker=docker, notify=_notify)
        report = run_checks(read_book(file), result).report
        if not report.passed:
            _fail("The recipe does not pass xltidy check, so it cannot be expected.")
        expected = Expected(
            hash_file(file),
            result,
            _read_pairs(figures, "."),
            _read_pairs(unit or [], "="),
        )
        expected.save(to)
    except (ReadError, RunError, InvalidResultError, ExpectedError, OSError) as error:
        _fail(str(error))
    typer.echo(f"Saved: {to}")


@app.command()
def score(
    file: _File,
    recipe: _Recipe,
    expected: Annotated[Path, typer.Option(exists=True, dir_okay=False)],
    docker: _Docker = False,
) -> None:
    """Compare the result of a recipe with the expected one."""
    try:
        right = Expected.load(expected)
        if right.file_hash != hash_file(file):
            _fail(f"{expected} was saved from another file, not from {file}.")
        result = run_recipe(file, recipe, use_docker=docker, notify=_notify)
        book = read_book(file)
        report = run_checks(book, result).report
        comparison = compare(book, right, result)
    except (ReadError, RunError, InvalidResultError, ExpectedError) as error:
        _fail(str(error))
    typer.echo(render(comparison))
    typer.echo(f"\nxltidy check: {'passed' if report.passed else 'failed'}")


def render(comparison: Comparison) -> str:
    """Describe a comparison as plain text."""
    lines = [f"Expected figures: {comparison.total:,}"]
    for outcome, finding in comparison.outcomes.items():
        lines.append(f"  {_NAMES[outcome] + ':':<24}{finding.count:>10,}")
    for outcome, finding in comparison.outcomes.items():
        # What to review has its own list.
        if finding.count and outcome not in (Outcome.RIGHT, Outcome.REVIEW):
            lines += ["", f"{_NAMES[outcome]}, for example:"]
            lines += [f"  {example}" for example in finding.examples]
    moved = {
        label: columns
        for label, columns in comparison.columns.items()
        if {column.rpartition(".")[2] for column in columns}
        != {label.rpartition(".")[2]}
    }
    if moved:
        lines += ["", "Labels in columns with another name:"]
        for label, columns in moved.items():
            # The names come from the recipe, which is not trusted.
            names = [quote(n) for n in sorted(columns, key=lambda n: -columns[n])]
            more = ", ..." if len(names) > 3 else ""
            lines.append(f"  {label}: {', '.join(names[:3])}{more}")
    if comparison.labels:
        lines += ["", "Labels with problems:"]
        for label, counts in comparison.labels.items():
            texts = [f"{_NAMES[o].lower()} {n:,}" for o, n in sorted(counts.items())]
            lines.append(f"  {label}: {', '.join(texts)}")
    if comparison.reviews:
        lines += ["", "To review by a person, with how many figures have it:"]
        reviews = sorted(comparison.reviews.items(), key=lambda item: -item[1])
        lines += [f"  {count:,}: {text}" for text, count in reviews[:_MAX_REVIEWS]]
        if len(reviews) > _MAX_REVIEWS:
            lines.append(f"  ... {len(reviews) - _MAX_REVIEWS:,} more")
    if comparison.repeated.count:
        lines += ["", f"In more than one row: {comparison.repeated.count:,}"]
        lines += [f"  {example}" for example in comparison.repeated.examples]
    if comparison.extra:
        lines += ["", "Numbers that are not expected, such as totals:"]
        for column, finding in comparison.extra.items():
            lines.append(
                f"  {quote(column)}: {finding.count:,}, such as {finding.examples[0]}"
            )
    if comparison.not_compared:
        names = ", ".join(comparison.not_compared)
        lines += ["", f"Tables without figures, not compared: {names}"]
    score = f"Score: {comparison.score:.1f} %"
    if count := comparison.outcomes[Outcome.REVIEW].count:
        highest = f"{comparison.highest_score:.1f} %"
        score += f" (up to {highest} if the {count:,} to review are right)"
    return "\n".join([*lines, "", score])


def _read_pairs(texts: list[str], mark: str) -> dict[str, str]:
    """Read options such as table.column, with one for each table."""
    pairs = {}
    for text in texts:
        table, _, content = text.partition(mark)
        if not (table and content):
            raise ExpectedError(f"{text!r} must be like table{mark}something.")
        if table in pairs:
            raise ExpectedError(f"The table {table!r} is twice. Give it only once.")
        pairs[table] = content
    return pairs


def _notify(message: str) -> None:
    typer.echo(message, err=True)


def _fail(message: str) -> None:
    typer.echo(f"Error: {message}", err=True)
    raise typer.Exit(code=1)


if __name__ == "__main__":
    app(prog_name="python -m benchmark")
