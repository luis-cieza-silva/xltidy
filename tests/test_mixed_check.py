"""Totals that are in a table as if they were one more item."""

import random
from time import perf_counter

import pytest

from xltidy.book import Book
from xltidy.checks import run_checks
from xltidy.detect import FileType
from xltidy.mixed_check import _DECLARED, _MIXED, check_mixed_totals
from xltidy.recipe import Result, Table, Total, Value

from .test_coverage_check import make_sheet

# Two zones with their cities. In February there are no sales in Ica.
SALES = [
    ["Coast", 1310, 2150, 3712],
    ["Lima", 1100, 2150, 3100],
    ["Ica", 210, 0, 612],
    ["Andes", 5744, 10839, 15947],
    ["Cusco", 5012, 10017, 15031],
    ["Puno", 732, 822, 916],
]
ZONES = {1: "Coast", 4: "Andes"}


def make_table(rows, labels=lambda row: {"city": f"Data!A{row}"}, wide=False):
    """Make a row for each figure, or for each row of the file."""
    made = []
    for number, row in enumerate(rows, start=1):
        names = {
            name: Value(None if origin is None else row[0], origin or "Data!H1")
            for name, origin in labels(number).items()
        }
        figures = {
            f"month_{column}": Value(
                row["ABCDE".index(column)], f"Data!{column}{number}"
            )
            for column in "BCDE"[: len(row) - 1]
        }
        if wide:
            made.append({**names, **figures})
            continue
        made += [
            {**names, "month": Value(name, "file:x"), "sales": figure}
            for name, figure in figures.items()
        ]
    return Table("t", made)


def check(table, *totals):
    return check_mixed_totals(Result([table], [], list(totals)))


ZONE_TOTALS = [
    Total(f"Data!{column}{row}", f"Data!{column}{row + 1}:{column}{row + 2}")
    for column in "BCD"
    for row in ZONES
]


@pytest.mark.parametrize("wide", [False, True])
def test_a_zone_in_the_column_of_the_cities(wide):
    report = check(make_table(SALES, wide=wide))

    assert report.passed and report.has_doubts
    assert list(report.warnings) == [_MIXED]
    andes, coast = report.warnings[_MIXED].examples
    assert andes == (
        "Table 't', column 'city': 'Andes' is the sum of 'Cusco' and 'Puno', in 3 of "
        "its 3 figures, such as 'Data!B4'"
    )
    # The figure of February is also the one of Lima, which says nothing.
    assert "'Coast' is the sum of 'Lima' and 'Ica', in 2 of its 2 figures" in coast


def test_a_zone_without_a_city():
    def label(row):
        zone = max(first for first in ZONES if first <= row)
        return {
            "zone": f"Data!A{zone}",
            "city": None if row in ZONES else f"Data!A{row}",
        }

    table = make_table(SALES, label)
    for number, row in enumerate(table.rows):
        zone = "Coast" if number < 9 else "Andes"
        row["zone"] = Value(zone, row["zone"].origins)

    [text] = check(table).warnings[_MIXED].examples
    assert "column 'city': if it is empty, the figure is the sum of" in text
    assert "in 5 of its 5 figures" in text


def test_a_declared_total_that_stays_in_the_table_is_only_a_note():
    report = check(make_table(SALES), *ZONE_TOTALS)

    assert list(report.warnings) == [_DECLARED] and not report.has_doubts


def test_a_total_over_its_subtotals():
    rows = [["Total", 7054, 12989, 19659], *SALES]

    report = check(make_table(rows))

    assert "'Total' is the sum of" in report.render()
    assert report.warnings[_MIXED].count == 3


def test_a_table_without_the_totals():
    zones = set(ZONES.values())
    rows = [r for r in make_table(SALES).rows if r["city"].value not in zones]

    assert not check(Table("t", rows), *ZONE_TOTALS).warnings
    assert not check(Table("t", rows)).warnings


@pytest.mark.parametrize(
    "rows",
    [
        # Only one year of the three.
        [["a", 3141593, 4159265, 5358979], ["b", 1141592, 1300117, 1700351]]
        + [["c", 2000001, 900731, 200093]],
        # Small figures are the sum of others by chance.
        [["a", 5, 7, 4], ["b", 2, 3, 1], ["c", 3, 4, 3], ["d", 9, 1, 8]],
        # The same figures in every year say the same as one year.
        [["a", 5030, 5030, 5030], ["b", 2010, 2010, 2010], ["c", 3020, 3020, 3020]],
        # The price of two trains and the price of one.
        [["a", 220190.48, 110095.24, 0], ["b", 110095.24, 110095.24, 110095.24]]
        + [["c", 110095.24, 0, 110095.24]],
        # The same figure and a zero.
        [["a", 8123, 9417, 7211], ["b", 8123, 9417, 7211], ["c", 0, 0, 0]],
    ],
)
def test_sums_by_chance(rows):
    assert not check(make_table(rows)).warnings


def test_indicators_with_other_figures_between_them_are_not_totals():
    """The workers are the sum of two indicators, each one with its regions."""
    rows = [
        ["Workers", 9120, 9377, 9811],
        ["Workers, north", 6011, 6129, 6402],
        ["Workers, south", 3108, 3249, 3410],
        ["Formal", 5007, 5111, 5298],
        ["Formal, north", 4099, 4201, 4307],
        ["Informal", 4113, 4266, 4513],
    ]

    assert not check(make_table(rows)).warnings


def test_a_column_that_tells_the_totals_apart():
    """Whoever adds up the column can leave them out with it."""

    def add_level(name):
        table = make_table(SALES)
        for row in table.rows:
            is_zone = row["city"].value in ZONES.values()
            row[name] = Value("zone" if is_zone else "city", "file:x")
        return check(table)

    assert not add_level("level").warnings


def test_a_mark_is_not_the_label_of_a_total():
    table = make_table(SALES)
    marks = {"Coast": "(e)", "Andes": "(e)", "Lima": "(r)", "Cusco": "(r)"}
    rows = [
        {"mark": Value(marks.get(row["city"].value), "file:x"), **row}
        for row in table.rows
    ]

    text = check(Table("t", rows)).render()
    assert "column 'city'" in text and "column 'mark'" not in text


def test_a_column_of_totals_does_not_hide_the_total_of_a_zone():
    rows = [[name, jan, feb, jan + feb] for name, jan, feb, _ in SALES]

    report = check(make_table(rows, wide=True))

    assert "'Andes' is the sum of 'Cusco' and 'Puno', in 3 of its 3" in report.render()


def test_a_code_and_a_year_are_not_figures():
    rows = [
        {
            "year": Value(2024, "Data!H1"),
            "code": Value(code, f"Data!A{code}"),
            "sales": Value(sales, f"Data!B{code}"),
        }
        for code, sales in ((1, 4117), (2, 8230), (3, 911), (4, 57))
    ]

    assert not check(Table("t", rows)).warnings


def test_the_result_says_that_some_figures_may_be_wrong():
    book = Book("x", FileType.XLSX, [make_sheet(SALES)])

    checked = run_checks(book, Result([make_table(SALES)]))

    assert checked.report.has_doubts
    assert _MIXED in checked.render()


@pytest.mark.parametrize("lowest", [0, -9999])
def test_many_figures_are_fast(lowest):
    chosen = random.Random(1)
    rows = [
        [f"c{r}", *(chosen.randint(lowest, 9999) for _ in range(4))]
        for r in range(4000)
    ]
    table = make_table(rows)
    start = perf_counter()

    assert not check(table).warnings

    assert perf_counter() - start < 5
