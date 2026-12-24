import pytest

from xltidy._dates import is_period
from xltidy.label_check import _HIDDEN_NUMBER, _PERIODS, check_labels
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


DRAFT = [
    ["City", "Jan", "Feb", "Mar", 123456],
    ["Lima", 10, "n.d.", 30],
    ["Ica", 5, 6, 7],
]


def check_draft(letters="BCDE", hidden=(5,), rows=DRAFT, with_figures=True):
    sheet = make_sheet(rows, hidden_columns=set(hidden))
    table = []
    for number in (2, 3):
        for letter in letters:
            index = "ABCDE".index(letter)
            row = {"city": Value(rows[number - 1][0], f"Data!A{number}")}
            row["month"] = Value(rows[0][index], f"Data!{letter}1")
            if with_figures:
                line = rows[number - 1]
                figure = line[index] if index < len(line) else None
                row["sales"] = Value(figure, f"Data!{letter}{number}")
            table.append(row)
    return check_labels(make_book(sheet), Result([Table("sales", table)]))


def test_a_hidden_number_between_the_labels_is_a_doubt():
    report = check_draft()

    assert report.has_doubts
    assert report.warnings[_HIDDEN_NUMBER].examples == [
        "Table 'sales', column 'month': 'Data!E1' has 123456"
    ]


def test_a_hidden_number_between_years_is_a_doubt_if_it_is_not_a_year():
    header = ["City", 2021, 2022, "2023 (e)", 777]

    report = check_draft(rows=[header, *DRAFT[1:]])

    assert report.warnings[_HIDDEN_NUMBER].examples == [
        "Table 'sales', column 'month': 'Data!E1' has 777"
    ]


def test_hidden_figures_are_not_labels_of_years():
    # The visible figures could be years, and the hidden ones could not.
    rows = [["City", "Jan", "Feb"], ["Lima", 1950, 2020], ["Ica", 7, 8]]
    sheet = make_sheet(rows, hidden_rows={3})
    table = [
        {
            "city": Value(rows[number - 1][0], f"Data!A{number}"),
            "sales": Value(rows[number - 1][column], f"Data!{letter}{number}"),
        }
        for number in (2, 3)
        for column, letter in ((1, "B"), (2, "C"))
    ]

    report = check_labels(make_book(sheet), Result([Table("sales", table)]))

    assert not report.warnings


@pytest.mark.parametrize(
    "options",
    [
        {"letters": "BCD"},
        # Excel shows it, so it can be a label.
        {"hidden": ()},
        # A list of what the file hides.
        {"with_figures": False},
        # The other labels are numbers too.
        {"rows": [["City", 2021, 2022, 2023, 2020], *DRAFT[1:]]},
        {"rows": [["City", 2021, "2022 P/", "2023 P/", 2020], *DRAFT[1:]]},
    ],
)
def test_numbers_that_can_be_labels(options):
    assert _HIDDEN_NUMBER not in check_draft(**options).warnings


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
