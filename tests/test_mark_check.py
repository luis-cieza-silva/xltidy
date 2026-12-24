import pytest

from xltidy.mark_check import _LOST, find_mark
from xltidy.origin_check import check_origins
from xltidy.recipe import Result, Table, Value

from .test_origin_check import make_book

CELLS = {
    "A1": "April P/",
    "A2": "P/ Preliminary figures.",
    "A3": "May",
    "B1": "1,234 (e)",
    "B2": 10,
}


def check(*rows):
    return check_origins(make_book(CELLS), Result([Table("sales", list(rows))]))


@pytest.mark.parametrize(
    ("text", "mark"),
    [
        ("April P/", "P"),
        ("Abril\np/ ", "p"),
        ("2024 (e)", "e"),
        ("2024 1/", "1"),
        ("1,234 (12)", "12"),
        ("2024E", "E"),
        ("2024 P/", "P"),
        ("2024*", "*"),
        ("12.5 **", "**"),
        ("2024 (*)", "*"),
        ("2024 ¹", "¹"),
        # A footnote of a name.
        ("Lead 1/", None),
        ("Lima (12)", None),
        ("Lima*", None),
        # Units, codes, words, and marks without anything to mark.
        ("Sales (kg)", None),
        ("Sales (US$)", None),
        ("Sales in S/", None),
        ("Area in m²", None),
        ("and/or", None),
        ("Group A", None),
        ("P/", None),
        ("(5)", None),
        ("*", None),
        ("P/ Preliminary figures.", None),
        ("12024E", None),
        (2024, None),
        (None, None),
    ],
)
def test_marks_at_the_end_of_a_text(text, mark):
    assert find_mark(text) == mark


def test_a_mark_that_the_rows_lose_warns_once():
    sales = Value(10, "Data!B2")

    report = check(
        {"month": Value("April", "Data!A1"), "sales": sales},
        {"month": Value("April", "Data!A1"), "sales": Value(1234, "Data!A3")},
    )
    assert not report.passed and _LOST not in report.warnings

    report = check(
        {"month": Value("April", "Data!A1"), "sales": sales},
        {"month": Value("April", "Data!A1"), "sales": Value(None, "Data!C9")},
    )
    # C9 is out of the sheet, so nothing else is said either.
    assert not report.passed

    report = check(
        {"month": Value("April", "Data!A1"), "sales": sales},
        {"month": Value("May", "Data!A3"), "sales": sales},
    )
    assert report.passed and not report.has_doubts
    assert report.warnings[_LOST].examples == [
        "Table 'sales', column 'month': 'Data!A1' has 'April P/', and its rows do not "
        "have the mark"
    ]


def test_a_figure_can_lose_its_mark_too():
    report = check({"sales": Value(1234, "Data!B1")})

    assert "'1,234 (e)', and its rows do not have the mark" in report.render()


@pytest.mark.parametrize(
    "row",
    [
        {"month": Value("April P/", "Data!A1")},
        {"month": Value("April", "Data!A1"), "status": Value("P/", "Data!A1")},
        {"month": Value("April", "Data!A1"), "status": Value("P", "Data!A1")},
        # What the mark means says the same.
        {
            "month": Value("April", "Data!A1"),
            "status": Value("Preliminary figures", "Data!A2"),
        },
    ],
)
def test_marks_that_are_kept(row):
    assert _LOST not in check(row).warnings


def test_a_row_without_the_mark_is_found_among_others_that_have_it():
    report = check(
        {"month": Value("April", "Data!A1"), "status": Value("P/", "Data!A1")},
        {"month": Value("April", "Data!A1"), "status": Value(None, "Data!A1")},
    )

    assert report.warnings[_LOST].count == 1
