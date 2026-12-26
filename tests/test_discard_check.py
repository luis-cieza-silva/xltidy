from dataclasses import replace

import pytest

from xltidy.book import Book, Visibility
from xltidy.checks import run_checks
from xltidy.detect import FileType
from xltidy.discard_check import (
    _EMPTY,
    _MOST_DISCARDED,
    _NO_FIGURES,
    check_discarded_data,
)
from xltidy.fillers import FillerNumbers
from xltidy.recipe import Discard, Result, Table, Total, Value

from .test_coverage_check import make_sheet

# Two sheets with the same form: two stores, with their sales of two years.
SALES = [["Store", "2023", "2024"], ["North", 10, 12], ["South", 20, 23]]
COSTS = [["Store", "2023", "2024"], ["North", 4, 5], ["South", 8, 9]]
INDEX = [["Contents", "Page"], ["Sales", 1], ["Costs", 2], ["Staff", 3]]


def make_book(**sheets):
    made = [make_sheet(rows, name) for name, rows in sheets.items()]
    return Book("report.xlsx", FileType.XLSX, made)


def make_result(book, used=(), discarded=(), totals=()):
    """Return a result with one row for each cell of the ranges, such as "Sales!B2"."""
    cells = {
        f"{s.name}!{c.coordinate}": c for s in book.sheets for c in s.cells.values()
    }
    rows = [{"value": Value(cells[origin].value, origin)} for origin in used]
    rows = rows or [{"value": Value(None, "file:report.xlsx")}]
    return Result([Table("t", rows)], list(discarded), list(totals))


def check(book, *used, discarded=(), totals=()):
    return check_discarded_data(book, make_result(book, used, discarded, totals)).report


ALL_SALES = ["Sales!B2", "Sales!C2", "Sales!B3", "Sales!C3"]


def test_a_recipe_that_discards_the_whole_file_fails():
    book = make_book(Sales=SALES, Costs=COSTS)
    everything = [
        Discard(name, "A1:C3", "data not read") for name in ("Sales", "Costs")
    ]

    report = check(book, discarded=everything)

    assert not report.passed
    assert _EMPTY in report.failures
    assert report.failures[_NO_FIGURES].examples == [
        "'Sales': 4 discarded as 'data not read', and 0 in the tables",
        "'Costs': 4 discarded as 'data not read', and 0 in the tables",
    ]


def test_all_the_checks_together_do_not_let_it_pass():
    book = make_book(Sales=SALES)
    result = make_result(book, discarded=[Discard("Sales", "A1:C3", "not needed")])

    checked = run_checks(book, result)

    assert not checked.report.passed
    assert "Result: failed." in checked.render()
    assert checked.accounting.discarded["not needed"].is_suspicious


def test_a_title_in_a_table_does_not_make_it_pass():
    book = make_book(Sales=SALES)

    report = check(book, "Sales!A1", discarded=[Discard("Sales", "A2:C3", "other")])

    assert list(report.failures) == [_NO_FIGURES]


def test_a_sheet_that_is_discarded_is_a_doubt():
    book = make_book(Sales=SALES, Costs=COSTS)

    report = check(book, *ALL_SALES, discarded=[Discard("Costs", "A1:C3", "draft")])

    assert report.passed and report.has_doubts
    assert report.warnings[_MOST_DISCARDED].examples == [
        "'Costs': 4 discarded as 'draft', and 0 in the tables"
    ]


def test_one_figure_in_a_table_does_not_hide_the_others():
    book = make_book(Sales=SALES, Costs=COSTS)
    rest = [Discard("Costs", "C2", "a"), Discard("Costs", "B3:C3", "b")]
    more = make_book(Sales=SALES, Costs=[*COSTS, ["East", 1, 2]])

    report = check(
        more, *ALL_SALES, "Costs!B2", discarded=[*rest, Discard("Costs", "B4:C4", "c")]
    )

    [example] = report.warnings[_MOST_DISCARDED].examples
    assert "'Costs': 5 discarded as" in example and "1 in the tables" in example
    # Most of the figures are in the table, so it can be a draft next to it.
    assert not check(book, *ALL_SALES, "Sales!A2", "Costs!B2", "Costs!B3").warnings


def test_the_reasons_are_counted_and_cut():
    rows = [["Store", "a", "b"]] + [[f"S{i}", i, i + 1] for i in range(1, 6)]
    book = make_book(Sales=SALES, Costs=rows)
    reasons = [Discard("Costs", f"B{i}:C{i}", f"reason {i}") for i in range(2, 7)]

    [example] = (
        check(book, *ALL_SALES, discarded=reasons).warnings[_MOST_DISCARDED].examples
    )

    assert example.count("reason") == 3 and "..." in example


@pytest.mark.parametrize("name", ["Index", "Codes"])
def test_the_pages_of_an_index_are_not_data(name):
    book = make_book(Sales=SALES, **{name: INDEX})

    assert not check(
        book, *ALL_SALES, discarded=[Discard(name, "A1:B4", "index")]
    ).warnings


def test_totals_are_not_lost_figures():
    total = [["Total", 14, 17], ["Total", 14, 17]]
    book = make_book(Sales=SALES, Costs=total)
    discarded = [Discard("Costs", "A1:C2", "total")]
    totals = [
        Total(f"Costs!{column}{row}", [f"Sales!{column}2", f"Sales!{column}3"])
        for column in "BC"
        for row in (1, 2)
    ]

    assert check(book, *ALL_SALES, discarded=discarded).has_doubts
    assert not check(book, *ALL_SALES, discarded=discarded, totals=totals).has_doubts

    # Another check can find the ones that the recipe does not declare.
    added = {("Costs", (row, column)) for row in (1, 2) for column in (2, 3)}
    result = make_result(book, ALL_SALES, discarded)
    assert not check_discarded_data(book, result, added).report.has_doubts


@pytest.mark.parametrize("empty", [0, -999999.999, 2999999.997])
def test_zeros_and_missing_data_are_not_figures(empty):
    # The third number is the sum of three missing figures, without its sign.
    missing = [
        ["A", -999999.999, -999999.999],
        ["B", empty, empty],
        ["C", empty, empty],
    ]
    book = make_book(Sales=SALES, Costs=missing)

    report = check(book, *ALL_SALES, discarded=[Discard("Costs", "A1:C3", "no data")])

    assert not report.has_doubts


def test_hidden_sheets_have_their_own_check():
    book = make_book(Sales=SALES, Costs=COSTS)
    book.sheets[1] = replace(book.sheets[1], visibility=Visibility.HIDDEN)

    report = check(book, *ALL_SALES, discarded=[Discard("Costs", "A1:C3", "a copy")])

    assert not report.has_doubts


def test_a_file_without_figures_can_have_only_texts():
    book = make_book(Stores=[["Store", "City"], ["North", "Lima"], ["South", "Cusco"]])

    report = check(book, "Stores!A2", discarded=[Discard("Stores", "A1:B1", "header")])

    assert report.passed and not report.warnings
    assert _EMPTY in check(book).failures


def test_an_empty_file_has_nothing_to_put_in_a_table():
    assert check(make_book(Sheet1=[])).passed


def test_the_numbers_that_stand_for_missing_data():
    numbers = FillerNumbers(make_book(A=[[-999999.999, -999999.999, -99, 5]]))

    assert -999999.999 in numbers and 999999.999 in numbers
    assert -1999999.998 in numbers and 1999999.998 in numbers
    assert 5 not in numbers and -99 not in numbers and "text" not in numbers


def test_the_years_of_a_header_are_not_figures():
    # Only the header has numbers: the figures are missing.
    years = [["", "2023", 2024.0], ["Store", 2023, "2024"], ["North", "-", "-"]]
    book = make_book(Sales=SALES, Costs=years)
    discarded = [Discard("Costs", "A1:C3", "no figures")]

    assert not check(book, *ALL_SALES, discarded=discarded).has_doubts

    # A table with only the years does not have the figures.
    header = ["Sales!B1", "Sales!C1"]
    report = check(book, *header, discarded=[Discard("Sales", "A2:C3", "other")])
    assert list(report.failures) == [_NO_FIGURES]


def test_as_many_discarded_as_in_the_tables_is_not_most_of_them():
    book = make_book(Sales=[*SALES, ["East", 1, 2], ["West", 3, 4]])
    half = [Discard("Sales", "B4:C5", "draft")]

    assert not check(book, *ALL_SALES, discarded=half).has_doubts
    assert check(book, *ALL_SALES[1:], discarded=half).has_doubts


def test_hidden_rows_have_their_own_check():
    book = make_book(Sales=SALES, Costs=COSTS)
    discarded = [Discard("Costs", "A1:C3", "a copy")]
    assert check(book, *ALL_SALES, discarded=discarded).has_doubts

    book.sheets[1].hidden_rows.update({2, 3})

    assert not check(book, *ALL_SALES, discarded=discarded).has_doubts


def test_a_short_number_that_repeats_is_missing_data():
    numbers = FillerNumbers(make_book(A=[[-99, -99, 5]]))

    assert -99 in numbers
    # A sum of them is too common to say anything.
    assert -198 not in numbers and 99 not in numbers


def test_totals_that_nobody_declares_are_not_lost_figures():
    # It has more totals than figures.
    rows = [
        ["Store", "a", "b", "Both"],
        ["N1", 101, 212, 313],
        ["N2", 203, 423, 626],
        ["North", 304, 635, 939],
        ["S1", 307, 519, 826],
        ["S2", 411, 733, 1144],
        ["South", 718, 1252, 1970],
        ["Total", 1022, 1887, 2909],
    ]
    book = make_book(Sales=rows)
    used = [f"Sales!{column}{row}" for column in "BC" for row in (2, 3, 5, 6)]
    cells = ("D2:D7", "B4:C4", "B7:C7", "B8:D8")
    discarded = [Discard("Sales", place, "total") for place in cells]

    checked = run_checks(book, make_result(book, used, discarded))

    assert checked.accounting.totals == 13
    assert _MOST_DISCARDED not in checked.report.warnings
    # Without the sums that the other check found, they look like data.
    assert check(book, *used, discarded=discarded).has_doubts


def test_the_summary_says_how_many_numbers_were_discarded():
    pages = [["Contents", "Page"], ["Stores", 1], ["Staff", 2]]
    book = make_book(Stores=[["North", 5]], Index=pages)
    index = Discard("Index", "A1:B3", "index")

    checked = run_checks(book, make_result(book, ["Stores!A1", "Stores!B1"], [index]))

    assert checked.summary == (
        "The checks passed. The recipe discards 2 numbers: read the reasons."
    )


def test_a_file_with_one_column_of_figures_cannot_lose_it_without_a_doubt():
    book = make_book(Sales=[["Store", "Sales"], ["North", 10], ["South", 20]])
    names = ["Sales!A2", "Sales!A3"]
    discarded = [Discard("Sales", "A1:B1", "header"), Discard("Sales", "B2:B3", "x")]

    checked = run_checks(book, make_result(book, names, discarded))

    # It could also be an index, and then a failure could not be corrected.
    assert checked.report.warnings[_NO_FIGURES].is_doubtful
    assert checked.accounting.discarded["x"].is_suspicious

    one = make_book(Sales=[["Store", "Version"], ["North", 7]])
    alone = [Discard("Sales", "B2", "version of the form")]
    assert not check(one, "Sales!A2", discarded=alone).has_doubts
