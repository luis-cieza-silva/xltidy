import pytest

from xltidy._dates import is_period
from xltidy.label_check import _PERIODS, check_labels
from xltidy.recipe import Result, Table, Value

from .test_coverage_check import make_sheet
from .test_human import make_book

SALES = [["City", "Jan", "Feb P/", "Growth"], ["Lima", 10, 20, 100], ["Ica", 5, 6, 20]]


def check(rows, columns, sheets=("Data",), header=None):
    """Check a table with the cities of each sheet, and these columns of the file."""
    book = make_book(*(make_sheet(rows, name) for name in sheets))
    table = []
    for sheet in book.sheets:
        for number in range(2, len(rows) + 1):
            row = {"city": Value(rows[number - 1][0], f"{sheet.name}!A{number}")}
            row["sheet"] = Value(sheet.name, f"sheet:{sheet.name}")
            for name, letter in columns.items():
                place = f"{letter}{number}"
                value = rows[number - 1]["ABCD".index(letter)]
                row[name] = Value(value, f"{sheet.name}!{place}")
            if header:
                row["month"] = Value("Jan", f"{sheet.name}!{header}")
            table.append(row)
    return check_labels(book, Result([Table("sales", table)]))


@pytest.mark.parametrize("sheets", [("Data",), ("2023", "2024")])
def test_periods_as_columns_are_a_doubt(sheets):
    report = check(SALES, {"jan": "B", "feb": "C"}, sheets)

    assert report.passed and report.has_doubts
    assert report.warnings[_PERIODS].examples == [
        "Table 'sales': 'jan' is 'Jan', 'feb' is 'Feb P/'"
    ]


@pytest.mark.parametrize(
    ("columns", "header"),
    [
        # One period, which can be in the title of the report.
        ({"sales": "B"}, None),
        # Two different figures of the same period.
        ({"sales": "B", "growth": "D"}, None),
        # The table says the period of the other one.
        ({"sales": "B", "next": "C"}, "B1"),
    ],
)
def test_other_columns_are_right(columns, header):
    assert not check(SALES, columns, header=header).warnings


@pytest.mark.parametrize(
    ("content", "expected"),
    [
        (2024, True),
        ("2024", True),
        ("2024 P/", True),
        ("Abril P/", True),
        ("Ene-Mar 25", True),
        ("Ene. de 2024", True),
        ("Growth 2024", False),
        ("Total", False),
        ("Marcos", False),
        (1500, False),
        (2024.5, False),
        (True, False),
        (None, False),
        ("", False),
    ],
)
def test_headers_that_are_a_period(content, expected):
    assert is_period(content) == expected
