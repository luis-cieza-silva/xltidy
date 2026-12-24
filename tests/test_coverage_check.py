import re
from time import perf_counter

import pytest
from typer.testing import CliRunner

from xltidy.book import Book, Cell, CellType, Range, Sheet, Visibility
from xltidy.cli import app
from xltidy.coverage_check import (
    _HIDDEN_DISCARDED,
    _HIDDEN_LEFT_OUT,
    _HIDDEN_USED,
    _NOTHING,
    NUMBERS_WARNING,
    check_coverage,
)
from xltidy.detect import FileType
from xltidy.recipe import Discard, Result, Table, Total, Value

from .test_program import RECIPE


def make_sheet(rows, name="Data", **options):
    """Build a sheet from rows of values. None is an empty cell."""
    sheet = Sheet(name, 1, **options)
    for row, values in enumerate(rows, start=1):
        for column, value in enumerate(values, start=1):
            if value is not None:
                kind = CellType.TEXT if isinstance(value, str) else CellType.NUMBER
                sheet.cells[row, column] = Cell(row, column, value, kind)
    return sheet


def check(*sheets, used=(), discarded=(), totals=()):
    """Check a result that cites these cells."""
    book = Book("report.xlsx", FileType.XLSX, list(sheets))
    row = {"file": Value("report.xlsx", "file:report.xlsx")}
    row |= {origin: Value(1, origin) for origin in used}
    result = Result([Table("t", [row])], list(discarded), list(totals))
    return check_coverage(book, result)


def examples(findings):
    return [example for finding in findings.values() for example in finding.examples]


TABLE = [
    ["Region", "2024"],
    ["Lima", 10],
    ["Cusco", 5],
    ["Source: made up"],
]
USED = ["Data!B1", "Data!A2", "Data!B2", "Data!A3", "Data!B3"]
DISCARDED = [Discard("Data", "A1", "header"), Discard("Data", "A4", "source")]


def test_everything_is_used_or_discarded():
    coverage = check(make_sheet(TABLE), used=USED, discarded=DISCARDED)

    assert coverage.report.passed
    assert not coverage.report.warnings
    assert coverage.report.checks == {"No content was left out": "Passed: 7 cells"}
    assert coverage.render().splitlines() == [
        "  Sheet 'Data': 7 cells. In tables: 5. Discarded: 2. Left out: 0.",
        "  Discarded as 'header': 1 cell",
        "  Discarded as 'source': 1 cell",
    ]


def test_a_missing_row_fails():
    coverage = check(make_sheet(TABLE), used=USED[:3], discarded=DISCARDED)

    assert not coverage.report.passed
    assert coverage.report.checks == {"No content was left out": "Failed"}
    assert examples(coverage.report.failures) == [
        "'Data', A3:B3: 2 cells, the first is 'Cusco'"
    ]
    assert "Left out: 2." in coverage.render()


def test_a_missing_note_fails():
    coverage = check(make_sheet(TABLE), used=USED, discarded=DISCARDED[:1])

    assert examples(coverage.report.failures) == ["'Data', A4: 'Source: made up'"]


def test_a_missing_sheet_fails():
    coverage = check(
        make_sheet(TABLE), make_sheet(TABLE, "Other"), used=USED, discarded=DISCARDED
    )

    assert examples(coverage.report.failures) == [
        "'Other', A1:B4: 7 cells, the first is 'Region'"
    ]


def test_used_and_discarded_fails():
    everything = [Discard("Data", "A1:B4", "not needed")]

    coverage = check(make_sheet(TABLE), used=["Data!B2"], discarded=everything)

    assert not coverage.report.passed
    assert examples(coverage.report.failures) == ["'Data', B2: 10"]


def test_discards_without_content_warn():
    discarded = [
        *DISCARDED,
        Discard("Data", "D1:F9", "nothing"),
        Discard("Empty", "A1", "nothing"),
    ]

    coverage = check(
        make_sheet(TABLE), make_sheet([], "Empty"), used=USED, discarded=discarded
    )

    assert coverage.report.passed
    assert coverage.report.warnings[_NOTHING].count == 2
    assert "Empty" not in coverage.render()


def test_a_discard_in_a_sheet_that_does_not_exist_fails():
    discarded = [*DISCARDED, Discard("Dta", "A1", "typo")]

    coverage = check(make_sheet(TABLE), used=USED, discarded=discarded)

    assert examples(coverage.report.failures) == ["'Dta', A1"]


def test_discarded_numbers_warn_unless_they_are_totals():
    rows = [["Lima", 10], ["Total", 10], ["Cusco", "1,234.5"], ["Note 1", "1/"]]
    everything = [Discard("Data", "A1:B4", "not needed")]

    coverage = check(
        make_sheet(rows), discarded=everything, totals=[Total("Data!B2", "Data!B1")]
    )

    assert coverage.report.passed
    assert examples(coverage.report.warnings) == [
        "'Data', B1: 10",
        "'Data', B3: '1,234.5'",
    ]
    assert coverage.report.warnings[NUMBERS_WARNING].count == 2


def test_a_total_must_be_used_or_discarded_too():
    coverage = check(
        make_sheet([[1], [1]]), used=["Data!A1"], totals=[Total("Data!A2", "Data!A1")]
    )

    assert examples(coverage.report.failures) == ["'Data', A2: 1"]


def test_hidden_content_is_used_or_discarded_too():
    secret = make_sheet([[1, 2]], "Secret", visibility=Visibility.VERY_HIDDEN)

    coverage = check(
        make_sheet(TABLE, hidden_rows={3}), secret, used=USED[:3], discarded=DISCARDED
    )

    assert not coverage.report.passed
    assert list(coverage.report.failures) == [_HIDDEN_LEFT_OUT]
    assert examples(coverage.report.failures) == [
        "'Data', row 3, from A3: 2 cells, similar to the visible table next to it",
        "'Secret', the whole sheet, from A1: 2 cells",
    ]
    assert "Left out: 2. Hidden in Excel: 2." in coverage.render()


def test_hidden_content_can_be_discarded():
    secret = make_sheet([[1, 2]], "Secret", visibility=Visibility.HIDDEN)
    discarded = [*DISCARDED, Discard("Secret", "A1:B1", "a copy")]

    coverage = check(make_sheet(TABLE), secret, used=USED, discarded=discarded)

    assert coverage.report.passed
    # As with visible content, discarded numbers need a look.
    assert list(coverage.report.warnings) == [NUMBERS_WARNING]


PERIODS = [
    ["Region", "2023", "2024"],
    ["Lima", 8, 10],
    ["Cusco", 4, 5],
    ["Total", 12, 15],
]
VISIBLE = ["Data!C1", "Data!A2", "Data!C2", "Data!A3", "Data!C3"]
TOTALS = [Discard("Data", "A1", "header"), Discard("Data", "A4:C4", "total")]


def test_discarding_a_hidden_period_is_a_doubt():
    sheet = make_sheet(PERIODS, hidden_columns={2})
    copy = Discard("Data", "B1:B3", "a copy")

    report = check(sheet, used=VISIBLE, discarded=[*TOTALS, copy]).report

    assert report.passed and report.has_doubts
    assert report.warnings[_HIDDEN_DISCARDED].examples == [
        "'Data', column B, from B1: 4 cells, similar to the visible table next to it, "
        "discarded as 'a copy', 'total'"
    ]
    # The rest of the discarded numbers keep the usual warning.
    assert report.warnings[NUMBERS_WARNING].examples == ["'Data', C4: 15"]


def test_discarding_a_hidden_row_is_a_doubt():
    sheet = make_sheet(PERIODS, hidden_rows={3})
    used = ["Data!B1", "Data!C1", "Data!A2", "Data!B2", "Data!C2"]
    row = Discard("Data", "A3:C3", "a draft")

    report = check(sheet, used=used, discarded=[*TOTALS, row]).report

    assert "row 3, from B3: 2 cells" in examples(report.warnings)[0]
    assert report.has_doubts


def test_the_totals_of_a_hidden_period_in_the_table_are_no_doubt():
    sheet = make_sheet(PERIODS, hidden_columns={2})
    used = [*VISIBLE, "Data!B1", "Data!B2", "Data!B3"]

    report = check(sheet, used=used, discarded=TOTALS).report

    assert _HIDDEN_DISCARDED not in report.warnings and not report.has_doubts


@pytest.mark.parametrize(
    ("rows", "used"),
    [
        # Its numbers are in other rows.
        ([["", "", 1], ["", "", 2], ["", 9, ""], ["", 8, ""]], ["Data!C1", "Data!C2"]),
        # It is similar to other calculations, which are not in the tables.
        ([["", 5, 1, 7], ["", 6, 2, 8]], ["Data!D1", "Data!D2"]),
        # A column of a template that nobody filled.
        ([["", 0, 1], ["", 0, 2]], ["Data!C1", "Data!C2"]),
    ],
)
def test_hidden_numbers_that_are_no_doubt(rows, used):
    sheet = make_sheet(rows, hidden_columns={2})
    discarded = [Discard("Data", "B1:B4", "a draft")]
    if len(rows[0]) == 4:
        discarded.append(Discard("Data", "C1:C2", "a draft"))

    report = check(sheet, used=used, discarded=discarded).report

    assert report.passed and not report.has_doubts
    assert NUMBERS_WARNING in report.warnings


def test_visible_and_hidden_content_left_out_are_told_apart():
    coverage = check(make_sheet(TABLE, hidden_rows={3}), used=USED[:1])

    assert examples(coverage.report.failures) == [
        "'Data', A1: 'Region'",
        "'Data', A2:B2: 2 cells, the first is 'Lima'",
        "'Data', A4: 'Source: made up'",
        "'Data', row 3, from A3: 2 cells, similar to the visible table next to it",
    ]


def test_hidden_content_in_the_tables_warns():
    coverage = check(
        make_sheet(TABLE, hidden_columns={2}), used=USED, discarded=DISCARDED
    )

    assert coverage.report.passed
    assert list(coverage.report.warnings) == [_HIDDEN_USED]
    assert "Left out: 0. Hidden in Excel: 3." in coverage.render()


def test_what_counts_as_content():
    sheet = make_sheet([["Title", None, None], ["  \n"], [0], ["x"]])
    sheet.merged = [Range.parse("A1:C1")]
    sheet.cells[4, 1] = Cell(4, 1, None, CellType.NOT_CALCULATED)

    coverage = check(sheet)

    # Not the empty cells of a merged range nor the one with only spaces.
    assert coverage.sheets[0].total == 3
    assert examples(coverage.report.failures) == [
        "'Data', A1:A4: 3 cells, the first is 'Title'"
    ]


def test_covered_content_counts():
    sheet = make_sheet([["Title", "covered"]])
    sheet.merged = [Range.parse("A1:B1")]

    coverage = check(sheet, used=["Data!A1"])

    assert examples(coverage.report.failures) == ["'Data', B1: 'covered'"]


@pytest.mark.parametrize(
    ("used", "ranges"),
    [
        ([], ["A1:D3"]),
        (["Data!A1"], ["B1:D1", "A2:D3"]),
        (["Data!A2", "Data!D2"], ["A1:D1", "B2", "B3:D3"]),
        (["Data!A1", "Data!B2", "Data!B3"], ["B1:D1", "A2", "D2:D3"]),
    ],
)
def test_ranges_never_include_other_content(used, ranges):
    # C is empty in every row, and A in the last one.
    rows = [["a", "b", None, "d"], ["a", "b", None, "d"], [None, "b", None, "d"]]
    sheet = make_sheet(rows)

    coverage = check(sheet, used=used)

    found = examples(coverage.report.failures)
    assert [re.match(r"'Data', ([A-Z0-9:]+): ", text)[1] for text in found] == ranges
    # What the message says is enough to fix the recipe.
    discarded = [Discard("Data", cells, "x") for cells in ranges]
    assert check(sheet, used=used, discarded=discarded).report.passed


def test_the_report_has_a_limit():
    sheets = [make_sheet([["a"]], f"S{n}") for n in range(40)]
    used = [f"S{n}!A1" for n in range(39)]
    reasons = [Discard("S39", "A1", "x")]

    text = check(*sheets, used=used).render()

    assert text.splitlines()[0].startswith("  Sheet 'S39'")
    assert "... 10 more sheets" in text
    assert check(*sheets, used=used, discarded=reasons).report.passed


def test_names_cannot_control_the_terminal():
    sheet = make_sheet([["a\x1b[2J\nb", 1]], "D\x1b[2J")

    coverage = check(sheet, discarded=[Discard("D\x1b[2J", "B1", "r\x1b[2J\nx")])

    text = coverage.render() + coverage.report.render()
    assert "\x1b" not in text
    assert len(text.splitlines()) == 5


def test_a_large_file_is_fast():
    sheet = make_sheet([[1, "a"] * 25 for _ in range(4_000)])
    # A checkerboard: the worst case to group.
    whole = [Discard("Data", "A1:XFD1048576", f"reason {n}") for n in range(20)]

    start = perf_counter()
    check(sheet, used=[f"Data!A{row}" for row in range(1, 4_001)])
    check(sheet, discarded=whole)

    assert perf_counter() - start < 10


# The command.


def test_check_fails_when_something_is_left_out(tmp_path, xlsx_file):
    path = tmp_path / "recipe.py"
    path.write_text(RECIPE.replace('"text": Value(cell.text, cell), ', ""))

    results = [
        CliRunner().invoke(
            app, [command, str(xlsx_file), "--recipe", str(path), "--ai"]
        )
        for command in ("check", "convert")
    ]

    for result in results:
        assert result.exit_code == 1
        assert "'Sheet1', A1: 'Region'" in result.stdout
        assert "Result: failed." in result.stdout
    assert not list(tmp_path.glob("*tidy*"))
