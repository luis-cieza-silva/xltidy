"""Run every check on the result of a recipe, and describe them for an AI agent."""

import re
import unicodedata
from dataclasses import dataclass, replace
from functools import cache

from xltidy.accounting import Accounting, count_numbers
from xltidy.book import Book, Range, Visibility
from xltidy.coverage_check import Coverage, check_coverage
from xltidy.discard_check import check_discarded_data
from xltidy.fillers import check_fillers
from xltidy.label_check import check_labels
from xltidy.lost_labels import check_lost_labels
from xltidy.mixed_check import check_mixed_totals
from xltidy.origin_check import check_origins
from xltidy.report import Report, quote
from xltidy.result import FILE_ORIGIN, InvalidResultError, Result, Table, Value
from xltidy.save import find_name_problem
from xltidy.totals_check import check_totals
from xltidy.unit_check import check_units

DOUBTS = "Some figures or labels may be wrong: review the warnings."

_BAD_NAME = (
    "These names are hard to use in databases and code. Use lowercase letters without "
    "accents, numbers and _."
)
_BAD_SHEET_NAME = (
    "The table cannot be saved in Excel with this name. Choose another one in the "
    "recipe."
)


@dataclass(slots=True)
class Checked:
    result: Result
    names: Report
    origins: Report
    coverage: Coverage
    totals: Report
    fillers: Report
    accounting: Accounting

    @property
    def report(self) -> Report:
        """What all the checks found together."""
        report = Report()
        for part in (
            self.names,
            self.fillers,
            self.origins,
            self.coverage.report,
            self.totals,
        ):
            report.add(part)
        return report

    @property
    def summary(self) -> str:
        """Say in one sentence what to trust, if no check failed."""
        if self.report.has_doubts:
            return DOUBTS
        if count := self.accounting.discarded_numbers:
            what = "1 number" if count == 1 else f"{count:,} numbers"
            return f"The checks passed. The recipe discards {what}: read the reasons."
        return "The checks found no problems."

    def render(self) -> str:
        """Return everything as plain text without decoration."""
        lines = ["The recipe ran and returned:"]
        for table in self.result.tables:
            columns = ", ".join(quote(column) for column in table.columns)
            lines.append(
                f"  Table {quote(table.name)}: {len(table.rows):,} rows ({columns})"
            )
        lines += [
            self.names.render(),
            self.fillers.render(),
            "",
            "Comparing the values with the cells they cite:",
            f"  Values: {self.result.count_values():,}",
            self.origins.render(),
            "",
            "Looking for content that the recipe left out:",
            self.coverage.render(),
            self.coverage.report.render(),
            "",
            "Adding up the parts of each total:",
            f"  Totals declared: {len(self.result.totals):,}",
            self.totals.render(),
            "",
        ]
        report = self.report
        lines.append("Result: passed." if report.passed else "Result: failed.")
        if report.passed and report.has_doubts:
            lines[-1] = f"Result: passed. {DOUBTS}"
        lines += [f"  {name}. {outcome}." for name, outcome in report.checks.items()]
        # A check that found nothing leaves an empty text, next to a blank line.
        return "\n".join(
            line for i, line in enumerate(lines) if line or (i and lines[i - 1])
        )


def run_checks(book: Book, result: Result, *, for_excel: bool = True) -> Checked:
    """Run the checks. A result that is only for CSV can have any name."""
    marked = mark_hidden(book, result)
    coverage, totals = check_coverage(book, result), check_totals(book, result)
    discarded = check_discarded_data(book, result, totals.added_up)
    coverage.report.add(discarded.report)
    suspicious = coverage.suspicious | totals.missing | discarded.suspicious
    names = check_names(marked, for_excel=for_excel)
    names.add(check_labels(book, result))
    names.add(check_lost_labels(book, result))
    names.add(check_units(book, result))
    totals.report.add(check_mixed_totals(result))
    return Checked(
        marked,
        names,
        check_origins(book, result),
        coverage,
        totals.report,
        check_fillers(book, result),
        count_numbers(book, result, totals.added_up, suspicious),
    )


def mark_hidden(book: Book, result: Result) -> Result:
    """Add a column to the tables that have rows from hidden content.

    A row is marked if any of its values comes from a hidden cell. This does not trust
    the recipe to say it.
    """
    sheets = {sheet.name: sheet for sheet in book.sheets}

    @cache
    def is_hidden(origin: str) -> bool:
        name, _, coordinate = origin.rpartition("!")
        if name not in sheets:
            # The name of a sheet or of the file, or a mistake that a check reports.
            return False
        sheet, cell = sheets[name], Range.parse(coordinate)
        return sheet.visibility is not Visibility.VISIBLE or sheet.hides(
            cell.first_row, cell.first_column
        )

    tables = []
    for table in result.tables:
        marks = [
            any(is_hidden(origin) for value in row.values() for origin in value.origins)
            for row in table.rows
        ]
        if any(marks):
            if table.hidden_column in table.columns:
                raise InvalidResultError(
                    f"Table {table.name!r} already has a column "
                    f"{table.hidden_column!r}. xltidy adds it: remove it from the "
                    "recipe, or choose another hidden_column."
                )
            rows = [
                {**row, table.hidden_column: Value(mark, f"{FILE_ORIGIN}{book.name}")}
                for row, mark in zip(table.rows, marks, strict=True)
            ]
            table = Table(table.name, rows, table.hidden_column)
        tables.append(table)
    return replace(result, tables=tables)


def check_names(result: Result, *, for_excel: bool = True) -> Report:
    """Look for names that Excel does not accept, or that are hard to use elsewhere."""
    report = Report()
    for table in result.tables:
        where = f"Table {quote(table.name)}"
        if for_excel and (problem := find_name_problem(table.name)):
            report.fail(_BAD_SHEET_NAME, f"{where}: {problem}")
        names = [(where, table.name)]
        names += [(f"{where}, column {quote(name)}", name) for name in table.columns]
        for description, name in names:
            better = _simplify(name)
            # Other alphabets have no simple form, so there is nothing to suggest.
            if better and better != name:
                report.warn(_BAD_NAME, f"{description}: {better} is better")
    return report


def _simplify(name: str) -> str:
    """Turn "Región Sur" into "region_sur"."""
    # In Spanish, "año" (year) without its ñ is another word, and not a nice one.
    name = re.sub(r"\baño", "anio", unicodedata.normalize("NFC", name.lower()))
    plain = unicodedata.normalize("NFKD", name).encode("ascii", "ignore").decode()
    return re.sub(r"[^a-z0-9]+", "_", plain).strip("_")
