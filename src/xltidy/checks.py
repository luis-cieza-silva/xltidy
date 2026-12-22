"""Run every check on the result of a recipe, and describe them for an AI agent."""

import re
import unicodedata
from dataclasses import dataclass

from xltidy.book import Book
from xltidy.coverage_check import Coverage, check_coverage
from xltidy.origin_check import check_origins
from xltidy.report import Report, quote
from xltidy.result import Result
from xltidy.totals_check import check_totals

_BAD_NAME = (
    "These names are hard to use in databases and code. Use lowercase letters without "
    "accents, numbers and _."
)


@dataclass(slots=True)
class Checked:
    result: Result
    names: Report
    origins: Report
    coverage: Coverage
    totals: Report

    @property
    def report(self) -> Report:
        """What all the checks found together."""
        report = Report()
        for part in (self.names, self.origins, self.coverage.report, self.totals):
            report.add(part)
        return report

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
        lines += [f"  {name}. {outcome}." for name, outcome in report.checks.items()]
        # A check that found nothing leaves an empty text, next to a blank line.
        return "\n".join(
            line for i, line in enumerate(lines) if line or (i and lines[i - 1])
        )


def run_checks(book: Book, result: Result) -> Checked:
    return Checked(
        result,
        check_names(result),
        check_origins(book, result),
        check_coverage(book, result),
        check_totals(book, result),
    )


def check_names(result: Result) -> Report:
    """Warn about names of tables and columns that are hard to use elsewhere."""
    report = Report()
    for table in result.tables:
        where = f"Table {quote(table.name)}"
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
