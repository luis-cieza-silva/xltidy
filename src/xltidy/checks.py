"""Run every check on the result of a recipe, and describe them for an AI agent."""

from dataclasses import dataclass

from xltidy.book import Book
from xltidy.coverage_check import Coverage, check_coverage
from xltidy.origin_check import check_origins
from xltidy.report import Report, quote
from xltidy.result import Result
from xltidy.totals_check import check_totals


@dataclass(slots=True)
class Checked:
    result: Result
    origins: Report
    coverage: Coverage
    totals: Report

    @property
    def report(self) -> Report:
        """What all the checks found together."""
        report = Report()
        for part in (self.origins, self.coverage.report, self.totals):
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
        check_origins(book, result),
        check_coverage(book, result),
        check_totals(book, result),
    )
