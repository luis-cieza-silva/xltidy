"""What the file says about some figures, and their rows do not."""

from datetime import date

import pytest

from xltidy.lost_labels import _JOINED, check_lost_labels
from xltidy.recipe import Result, Table, Value

from .test_coverage_check import make_sheet
from .test_human import make_book

# Two sheets with other titles


def join(first, second, names=("2022", "2023"), label=None, headers=("Zone", "Total")):
    """Join two sheets that only change in their title. The label is a function."""
    titles = (first, second)
    sheets = [
        make_sheet(
            [[title], [*headers], ["North", north], ["South", north + 680]], name
        )
        for title, name, north in zip(titles, names, (1530, 1811), strict=True)
    ]
    rows = [
        {
            "what": label(sheet) if label else Value(sheet.name, f"sheet:{sheet.name}"),
            "zone": Value(sheet.cells[row, 1].value, f"{sheet.name}!A{row}"),
            "total": Value(sheet.cells[row, 2].value, f"{sheet.name}!B{row}"),
        }
        for sheet in sheets
        for row in (3, 4)
    ]
    return check_lost_labels(make_book(*sheets), Result([Table("t", rows)]))


def cite_title(sheet):
    return Value(sheet.cells[1, 1].value, f"{sheet.name}!A1")


@pytest.mark.parametrize(
    ("first", "second", "options"),
    [
        ("Change of the volume", "Change of the prices", {}),
        ("Sales in soles, 2022", "Sales in dollars, 2023", {}),
        # Units that have only symbols, or two letters.
        ("(Thousands of S/)", "(Thousands of US$)", {}),
        ("People (number)", "People (%)", {}),
        ("Fish (TM)", "Fish (kg)", {}),
        ("Price ($)", "Price (S/)", {}),
        # Only one of the two says something else.
        ("Sales", "Sales in dollars", {}),
        ("Sales in dollars", "Sales", {}),
        # A month does not say the unit, and neither does the name of a place.
        ("Sales in soles", "Sales in dollars", {"names": ("Jan", "Feb")}),
        ("Sales in soles", "Sales in dollars", {"names": ("Lima", "Ica")}),
        # A short word of another label is not the start of the one that is lost.
        (
            "Rate per person",
            "Rate percentage",
            {"label": lambda sheet: Value("per", f"{sheet.name}!A1")},
        ),
        # The title is cited, but only for its year.
        (
            "Sales 2022, in soles",
            "Sales 2023, in dollars",
            {
                "label": lambda sheet: Value(int(sheet.name), f"{sheet.name}!A1"),
            },
        ),
    ],
)
def test_sheets_with_titles_that_no_row_has_are_a_doubt(first, second, options):
    report = join(first, second, **options)

    assert report.passed and report.has_doubts
    one, other = options.get("names", ("2022", "2023"))
    assert report.warnings[_JOINED].examples == [
        f"Table 't': '{one}!A1' is '{first}' and '{other}!A1' is '{second}'"
    ]


@pytest.mark.parametrize(
    ("first", "second", "options"),
    [
        ("Sales by zone", "Sales by zone", {}),
        # Only numbers and periods change.
        ("Table 3. Sales of 2022", "Table 4. Sales of 2023", {}),
        ("Sales, January 2024", "Sales, February 2024", {"names": ("Jan", "Feb")}),
        ("Sales until 31/12/22", "Sales until 30/11/23", {}),
        ("Population 1/", "Population 2/", {}),
        # The same words, written in another way.
        ("SALES según zona", "Sales segun zona", {}),
        # The rows say it, with the title, with a part of it or with the sheet.
        ("Change of the volume", "Change of the prices", {"label": cite_title}),
        ("Exports by zone", "Imports by zone", {"names": ("Exp", "Imp")}),
        ("Men with a job", "Women with a job", {"names": ("Men", "Women")}),
        # Another check looks for lost marks.
        ("April", "April P/", {}),
        ("n.d.", "Sales", {}),
        (
            "January 2024",
            "February 2024",
            {
                "names": ("1", "2"),
                "label": lambda sheet: Value(
                    date(2024, int(sheet.name), 1), f"{sheet.name}!A1"
                ),
            },
        ),
    ],
)
def test_sheets_with_titles_that_the_rows_have(first, second, options):
    assert not join(first, second, **options).warnings


def test_only_the_texts_over_the_figures_are_titles():
    sheets = [
        make_sheet([["North", total], [note]], name)
        for name, total, note in (("1", 1530, "Source: A"), ("2", 1811, "In review"))
    ]
    rows = [
        {
            "zone": Value("North", f"{sheet.name}!A1"),
            "total": Value(sheet.cells[1, 2].value, f"{sheet.name}!B1"),
        }
        for sheet in sheets
    ]

    result = Result([Table("t", rows)])
    assert not check_lost_labels(make_book(*sheets), result).warnings


def test_a_text_that_only_moved_is_in_both_sheets():
    first = make_sheet([["Source: A"], ["In soles"], ["North", 1530]], "1")
    second = make_sheet([["In soles"], ["Source: A"], ["North", 1811]], "2")
    rows = [
        {"zone": Value("North", f"{name}!A3"), "total": Value(total, f"{name}!B3")}
        for name, total in (("1", 1530), ("2", 1811))
    ]

    result = Result([Table("t", rows)])
    assert not check_lost_labels(make_book(first, second), result).warnings


def test_each_sheet_in_its_own_column_or_table():
    """The name of the column says it, or can say it."""
    sheets = [
        make_sheet([[title], ["North", 1530], ["South", 2210]], name)
        for title, name in (("Volume", "1"), ("Prices", "2"))
    ]
    values = {
        name: [
            {
                "zone": Value(zone, f"{name}!A{row}"),
                column: Value(total, f"{name}!B{row}"),
            }
            for row, zone, total in ((2, "North", 1530), (3, "South", 2210))
        ]
        for name, column in (("1", "volume"), ("2", "prices"))
    }
    wide = [one | other for one, other in zip(*values.values(), strict=True)]

    for tables in (
        [Table("t", wide)],
        [Table("volume", values["1"]), Table("prices", values["2"])],
    ):
        assert not check_lost_labels(make_book(*sheets), Result(tables)).warnings
