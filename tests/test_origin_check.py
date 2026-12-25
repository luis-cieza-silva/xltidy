from datetime import date, datetime, time
from time import perf_counter

import pytest

from xltidy._conversions import Source, find_match
from xltidy.book import Book, Cell, CellType, Range, Sheet
from xltidy.detect import FileType
from xltidy.origin_check import check_origins
from xltidy.recipe import Result, Table, Value
from xltidy.report import quote


def kind_of(value):
    if isinstance(value, bool):
        return CellType.BOOLEAN
    if isinstance(value, int | float):
        return CellType.NUMBER
    return CellType.TEXT if isinstance(value, str) else CellType.DATE


def make_book(cells, formats=None, name="Data"):
    """Build a workbook from {"A1": value}, with optional number formats."""
    sheet = Sheet(name, 1)
    for coordinate, value in cells.items():
        place = Range.parse(coordinate)
        row, column = place.first_row, place.first_column
        number_format = (formats or {}).get(coordinate, "General")
        sheet.cells[row, column] = Cell(
            row, column, value, kind_of(value), number_format=number_format
        )
    return Book("report 2024.xlsx", FileType.XLSX, [sheet])


def check(book, *values):
    """Check a table with one column. Each value is (value, origin)."""
    rows = [{"value": Value(*value)} for value in values]
    return check_origins(book, Result([Table("t", rows)]))


# Value, content of the cell, number format.
ALLOWED = [
    ("Lima", "Lima"),
    ("Lima", "  Lima\n"),
    ("Sector público", "Sector\npúblico"),
    ("Exportaciones", "Exporta-\nciones"),
    (1234, "1,234"),
    (1234.5, "1.234,5"),
    (1234567, "1 234 567"),
    (1234567, "1\u00a0234\u00a0567"),
    (1234567.8, "1'234'567.8"),
    (1234567, "12,34,567"),
    (0.5, ".5"),
    (-5, "-5"),
    (-5, "−5"),
    (-1234, "(1,234)"),
    (-1234.5, "S/ -1,234.5"),
    (-1234, "1,234-"),
    (1234, "US$ 1,234"),
    (12.5, "12.5%"),
    (0.125, "12.5%"),
    (2026, "2026A"),
    ("A", "2026A"),
    ("2026", "2026A"),
    (2024, "2024 1/"),
    (2024, "Enero 2023-2024"),
    (2024, "31.12.2024"),
    ("Lima", "Lima 1/"),
    ("1,234", "S/ 1,234"),
    (10, 10),
    (0.1 + 0.2, 0.1 + 0.2),
    (950670.7687719998, 950670768.7719998, "#,##0.0,"),
    (950670768.7719998, 950670768.7719998, "#,##0.0,"),
    (12.5, 0.125, "0.0%"),
    ("0101", 101, "0000"),
    ("26.20", 26.2, "00.00"),
    ("101", 101),
    (True, True),
    (date(2024, 1, 31), datetime(2024, 1, 31)),
    (date(2024, 1, 31), "31/01/2024"),
    (date(2024, 1, 31), "2024-01-31"),
    (date(2024, 1, 31), "31 de enero de 2024"),
    (date(2024, 1, 31), "January 31, 2024"),
    (date(2024, 1, 31), 20240131),
    (date(2024, 1, 1), "Ene-24"),
    (date(2024, 2, 29), "Febrero 2024"),
    (date(2024, 3, 1), "Março 2024"),
    (date(2024, 3, 1), 202403),
    (date(2024, 12, 31), 2024),
    ("2024-01", datetime(2024, 1, 31)),
    (2024, datetime(2024, 1, 31)),
    (datetime(2024, 1, 31, 8, 15), "2024-01-31 08:15"),
    (time(8, 15), "8:15"),
]

NOT_ALLOWED = [
    ("Cusco", "Lima"),
    ("Lim", "Lima"),
    ("lima", "Lima"),
    ("Peru", "Perú"),
    (234, "1,234"),
    (1, "1.5"),
    ("5", "1.5"),
    ("234", "1,234"),
    (5, "-5"),
    ("5", "-5"),
    (1234, "(1,234)"),
    (1234, "1,234-"),
    ("1,234", "(1,234)"),
    (12, "12.345.67"),
    (0, "-"),
    (0, "n.d."),
    (1.2, 1.23),
    (951, 950.67),
    (1234567890.1, 1234567890.12),
    (950670.8, 950670768.7719998, "#,##0.0,"),
    (950670.7687719998, 950670768.7719998),
    (12.5, 0.125),
    ("0101", 101),
    ("26.2", 26.24, "00.0"),
    (10**400, 10),
    (1, True),
    (True, 1),
    (True, "True"),
    (date(2024, 1, 15), "Enero 2024"),
    (date(2024, 2, 1), "Enero 2024"),
    (date(2024, 6, 1), 2024),
    (date(2023, 1, 31), "31/01/2024"),
    (date(2024, 1, 1), "15 de enero de 2024"),
    (date(2024, 1, 1), "Enero"),
    (datetime(2024, 1, 31, 8, 15), datetime(2024, 1, 31)),
    (datetime(2024, 1, 31, 8, 15), "31/01/2024"),
]


@pytest.mark.parametrize("case", ALLOWED, ids=repr)
def test_allowed_changes(case):
    value, *source = case

    assert find_match(value, [Source(*source)])


@pytest.mark.parametrize("case", NOT_ALLOWED, ids=repr)
def test_changes_that_are_not_allowed(case):
    value, *source = case

    assert find_match(value, [Source(*source)]) is None


@pytest.mark.parametrize(
    ("value", "contents"),
    [
        ("Sector público", ["Sector", "público"]),
        ("Enero 2005", ["2005", "Enero"]),
        ("2005 - Enero", ["2005", "Enero"]),
        ("150101", ["15", "01", "01"]),
        (2005, ["2005", "Año 2005"]),
        (date(2005, 1, 1), ["2005", "Enero"]),
        (date(2005, 3, 31), [2005, "3"]),
        (date(2005, 3, 15), ["2005", "Marzo", 15]),
    ],
)
def test_several_cells(value, contents):
    assert find_match(value, [Source(content) for content in contents])


@pytest.mark.parametrize(
    ("value", "contents"),
    [
        (15, [10, 5]),
        (12, [12, 5]),
        ("Lima", ["Lima", "Cusco"]),
        ("Lima Norte", ["Lima", "Sur"]),
        (date(2005, 1, 1), ["2005", "Febrero"]),
        (date(2005, 1, 1), ["2005", "Enero", "Lima"]),
        (date(2005, 3, 14), ["2005", "Marzo", 15]),
    ],
)
def test_several_cells_must_all_be_needed(value, contents):
    assert find_match(value, [Source(content) for content in contents]) is None


@pytest.mark.parametrize(
    ("value", "origin", "message"),
    [
        (1, "Other!A1", "There is no sheet 'Other'"),
        (1, "Data!Z99", "The sheet only uses A1:C3"),
        (None, "Data!Z99", "The sheet only uses A1:C3"),
        (2024, "sheet:Other", "There is no sheet 'Other'"),
        ("other", "file:other.xlsx", "The file is 'report 2024.xlsx'"),
        (1, "Data!B2", "cites an empty cell"),
        (0, "Data!B2", "cites an empty cell"),
        (None, "Data!A1", "its cell has content"),
        (None, "Data!C3", "its cell has content"),
        ("", "Data!A1", "its cell has content"),
    ],
)
def test_origins_that_fail(value, origin, message):
    report = check(make_book({"A1": 10, "C3": "12 p/"}), (value, origin))

    assert not report.passed
    assert message in report.render()


def test_values_from_names():
    book = make_book({"A1": 1}, name="Year 2005")

    assert check(book, (2005, "sheet:Year 2005")).passed
    assert check(book, (2024, "file:report 2024.xlsx")).passed
    assert not check(book, (2006, "sheet:Year 2005")).passed


def test_a_text_that_cites_the_wrong_cell_says_where_it_is():
    book = make_book({"A1": "Coast", "A2": " Andes ", "B3": "Coast", "A4": 5, "A5": 6})

    text = check(book, ("Andes", "Data!A1")).render()
    assert "'Andes' cites 'Data!A1', which has 'Coast'. 'Andes' is in A2" in text
    # A number can be in a cell that has nothing to do with it.
    assert " is in " not in check(book, (6, "Data!A4")).render()
    # Only a text of the same column.
    assert " is in " not in check(book, ("Andes", "Data!B3")).render()
    assert " is in " not in check(book, ("Coast", "sheet:Data")).render()


def test_a_text_that_is_in_two_cells_has_no_suggestion():
    book = make_book({"A1": "Total", "A2": "Lima", "A3": "Total"})

    assert " is in " not in check(book, ("Total", "Data!A2")).render()


def test_empty_values():
    book = make_book({"A1": "n.d.", "A2": "-", "A3": "Region", "C3": "x"})

    report = check(book, (None, "Data!B2"))
    assert report.passed and not report.warnings
    for mark in ("Data!A1", "Data!A2"):
        report = check(book, (None, mark))
        assert report.passed and not report.warnings
    report = check(book, (None, "Data!A3"))
    assert report.passed
    assert "which has 'Region'" in report.render()


@pytest.mark.parametrize("origin", ["sheet:2023", "file:report 2024.xlsx"])
def test_an_empty_value_without_a_cell(origin):
    """The file has nothing to cite for the city of a region."""
    book = make_book({"A1": "Region"}, name="2023")

    report = check(book, (None, origin))
    assert report.passed and not report.warnings
    # Another cell of the value still counts, and the name must be right.
    assert "which has 'Region'" in check(book, (None, [origin, "2023!A1"])).render()
    assert not check(book, (None, f"{origin}x")).passed


def test_merged_cells():
    book = make_book({"A1": "Group", "C2": 5})
    book.sheets[0].merged = [Range(1, 1, 1, 3)]

    assert check(book, ("Group", "Data!A1")).passed
    failed = check(book, ("Group", "Data!B1"))
    assert not failed.passed
    assert "The merged range has its content in A1" in failed.render()
    assert "A1 has 'Group'" in check(book, (None, "Data!B1")).render()


def test_formula_without_a_result():
    book = make_book({"A1": 1})
    book.sheets[0].cells[1, 1] = Cell(1, 1, None, CellType.NOT_CALCULATED)

    assert not check(book, (1, "Data!A1")).passed
    assert "formula" in check(book, (None, "Data!A1")).render()


@pytest.mark.parametrize(
    ("other", "value", "passed", "warns"),
    [
        # Nothing else in the column says how to read 1.234.
        ((5, "5"), 1234, True, True),
        ((5, "5"), 1.234, True, True),
        # 2.500,75 shows that the dot separates thousands.
        ((2500.75, "2.500,75"), 1234, True, False),
        ((2500.75, "2.500,75"), 1.234, False, False),
        ((2.5, "2.5"), 1.234, True, False),
        ((2.5, "2.5"), 1234, False, False),
    ],
)
def test_ambiguous_numbers_are_decided_by_the_column(other, value, passed, warns):
    book = make_book({"A1": "1.234", "A2": other[1]})

    report = check(book, (value, "Data!A1"), (other[0], "Data!A2"))

    assert report.passed is passed
    assert bool(report.warnings) is warns


def test_ambiguous_dates_are_decided_by_the_column():
    book = make_book({"A1": "03/04/2024", "A2": "25/04/2024"})
    april, march = date(2024, 4, 3), date(2024, 3, 4)
    clear = (date(2024, 4, 25), "Data!A2")

    assert "swapped" in check(book, (april, "Data!A1")).render()
    assert not check(book, (april, "Data!A1"), clear).warnings
    assert not check(book, (march, "Data!A1"), clear).passed


def test_units_that_excel_shows_differently():
    formats = {"A1": "#,##0.0,", "A2": "#,##0.0,", "A3": "#,##0.0,"}
    book = make_book({"A1": 5000, "A2": 7000, "A3": 0}, formats)
    zero = (0, "Data!A3")

    saved = check(book, (5000, "Data!A1"), (7000, "Data!A2"), zero)
    assert saved.passed
    assert "Excel shows these numbers divided by 1,000" in saved.render()
    shown = check(book, (5, "Data!A1"), (7, "Data!A2"), zero)
    assert shown.passed
    [message] = shown.warnings
    assert "divided by 1,000, as Excel shows them. Use the number that" in message
    assert len(shown.warnings[message].examples) == 2
    mixed = check(book, (5000, "Data!A1"), (7, "Data!A2"))
    assert "mixes numbers" in mixed.render()


def check_unit(number_format, *, name="sales", **labels):
    """Check a saved number whose row has labels taken from the title, in A1."""
    title = "Sales (Thousands of US$)"
    book = make_book({"A1": title, "B2": 289523}, {"B2": number_format})
    row = {key: Value(text, "Data!A1") for key, text in labels.items()}
    row[name] = Value(289523, "Data!B2")
    return check_origins(book, Result([Table("t", [row])]))


def test_a_saved_number_with_the_unit_that_excel_shows_fails():
    report = check_unit("#,##0,", unit="Thousands of US$")

    assert not report.passed and not report.warnings
    assert "The unit is wrong. Excel shows these numbers divided" in report.render()
    assert "Its unit is 'Thousands of US$'" in report.render()


@pytest.mark.parametrize(
    "other", [{"indicator": "Sales"}, {"currency": "US$"}, {"scale": "Thousands"}]
)
def test_other_labels_of_the_same_cell_do_not_make_the_unit_right(other):
    assert not check_unit("#,##0,", unit="Thousands of US$", **other).passed


def test_the_unit_can_also_be_in_the_name_of_the_column():
    report = check_unit("#,##0,", name="sales_thousands_usd", unit="US$")

    assert not report.passed
    assert "in the name of the column, 'sales_thousands_usd'" in report.render()


@pytest.mark.parametrize(
    ("number_format", "labels", "is_doubtful"),
    [
        # The file says the unit, and the table does not.
        ("#,##0,", {}, True),
        ("#,##0,", {"indicator": "Sales"}, True),
        # The scales are not the same, so nobody can be sure.
        ("#,##0,,", {"unit": "Thousands of US$"}, False),
        ("#,##0,,", {"unit": "US$"}, False),
    ],
)
def test_units_that_are_not_clear_only_warn(number_format, labels, is_doubtful):
    report = check_unit(number_format, **labels)

    assert report.passed
    assert "Check the unit" in report.render()
    assert report.has_doubts is is_doubtful


@pytest.mark.parametrize(
    "labels",
    [
        {"unit": "US$"},
        # Another name of the same currency.
        {"name": "sales_usd"},
        {"title": "Sales (Thousands of US$)", "unit": "US$"},
    ],
)
def test_a_unit_without_the_scale_of_the_file_is_right(labels):
    report = check_unit("#,##0,", **labels)

    assert report.passed and not report.warnings


@pytest.mark.parametrize(
    ("name", "is_right"), [("sales_soles", True), ("sales", False)]
)
def test_the_name_of_the_column_can_say_the_right_unit(name, is_right):
    book = make_book({"A1": "(Miles de soles)", "B2": 289523}, {"B2": "#,##0,"})
    table = Table("t", [{name: Value(289523, "Data!B2")}])

    assert bool(check_origins(book, Result([table])).warnings) != is_right


@pytest.mark.parametrize(
    ("table", "unit", "is_doubtful"),
    [("sales_soles", None, False), ("t", "Data!B1", False), ("t", None, True)],
)
def test_a_unit_that_is_anywhere_in_the_table_is_not_lost(table, unit, is_doubtful):
    cells = {"A1": "(Miles de soles)", "B1": "soles", "B2": 289523}
    book = make_book(cells, {"B2": "#,##0,"})
    row = {"unit": Value("soles", unit)} if unit else {}
    row["value"] = Value(289523, "Data!B2")

    report = check_origins(book, Result([Table(table, [row])]))

    # Nobody knows if it is the one of these figures.
    assert "Check the unit" in report.render()
    assert report.has_doubts is is_doubtful


def test_a_title_that_is_not_a_unit_says_nothing_about_the_divided_numbers():
    title = "Zones with over 5 thousand people"
    book = make_book({"A1": title, "B2": 289523}, {"B2": "#,##0,"})

    report = check_origins(
        book, Result([Table("t", [{"n": Value(289523, "Data!B2")}])])
    )

    assert report.warnings and not report.has_doubts


def check_shown(name="sales", table="t", **labels):
    """Check the number that Excel shows, 290, when the file saves 290,000."""
    book = make_book({"A1": "(Miles de soles)", "B2": 290000}, {"B2": "#,##0,"})
    row = {key: Value(text, "Data!A1") for key, text in labels.items()}
    row[name] = Value(290, "Data!B2")
    return check_origins(book, Result([Table(table, [row])]))


@pytest.mark.parametrize("options", [{"unit": "soles"}, {"name": "sales_soles"}])
def test_a_number_as_excel_shows_it_without_its_scale_fails(options):
    report = check_shown(**options)

    assert not report.passed and not report.warnings
    assert "these numbers divided by 1,000, as Excel shows them, but" in report.render()


@pytest.mark.parametrize(
    "options",
    [
        {"unit": "Miles de soles"},
        {"name": "sales_miles_soles"},
        {"name": "soles", "table": "sales_in_thousands"},
        # Nothing says the unit.
        {},
    ],
)
def test_a_number_as_excel_shows_it_only_warns_if_it_can_be_right(options):
    report = check_shown(**options)

    assert report.passed
    assert "Use the number that the file saves, with its own unit" in report.render()


def test_a_unit_that_applies_to_the_saved_number_is_right():
    report = check_unit("#,##0", unit="Thousands of US$")

    assert report.passed and not report.warnings


def test_percentages_can_be_given_as_excel_shows_them():
    book = make_book({"A1": 0.25}, {"A1": "0.0%"})

    assert not check(book, (25, "Data!A1")).warnings
    assert "multiplied by 100" in check(book, (0.25, "Data!A1")).render()


def test_codes_that_lose_their_zeros():
    book = make_book({"A1": "0101", "A2": 101}, {"A2": "0000"})

    assert "lost the zeros" in check(book, (101, "Data!A1")).render()
    assert "lost the zeros" in check(book, ("101", "Data!A2")).render()
    assert "lost the zeros" in check(book, (101, "Data!A2")).render()
    assert not check(book, ("0101", "Data!A1"), ("0101 ", "Data!A2")).warnings


def test_year_in_parentheses_gives_a_warning():
    book = make_book({"A1": "(2024)"})

    assert "positive" in check(book, (2024, "Data!A1")).render()
    assert not check(book, (-2024, "Data!A1")).warnings


MUTATIONS = {
    "one digit": (1235, "Data!B2"),
    "rounded": (0.83, "Data!B3"),
    "sum": (1240.5, ["Data!B2", "Data!B4"]),
    "sum citing one cell": (1240.5, "Data!B2"),
    "neighbor": (1234, "Data!B4"),
    "mark as zero": (0, "Data!B5"),
    "gap as zero": (0, "Data!C2"),
    "lost sign": (6, "Data!B6"),
    "part of a number": (234, "Data!B2"),
    "dropped": (None, "Data!B2"),
    "another label": ("Cusco", "Data!A2"),
    "number as boolean": (True, "Data!B7"),
}


@pytest.mark.parametrize("mutation", MUTATIONS)
def test_every_mutation_of_a_correct_table_fails(mutation):
    labels = {f"A{n}": name for n, name in enumerate("abcdefg", start=1)}
    book = make_book(
        labels
        | {"A2": "Lima", "B2": "1,234", "B3": 0.8345160538837944, "B4": 6.5}
        | {"B5": "n.d.", "B6": -6, "B7": 1, "C7": "x"}
    )
    correct = [
        ("Lima", "Data!A2"),
        (1234, "Data!B2"),
        (0.8345160538837944, "Data!B3"),
        (6.5, "Data!B4"),
        (None, "Data!B5"),
        (-6, "Data!B6"),
        (1, "Data!B7"),
    ]
    assert check(book, *correct).passed

    assert not check(book, MUTATIONS[mutation]).passed


def test_many_failures_show_a_few_examples_and_the_total():
    book = make_book({f"A{n}": n for n in range(1, 1201)})

    text = check(book, *((n + 0.5, f"Data!A{n}") for n in range(1, 1201))).render()

    assert "(1,200)" in text
    assert "1,195 more" in text
    assert "Table 't', row 1, column 'value': 1.5 cites 'Data!A1', which has 1" in text
    assert len(text.splitlines()) == 7


def test_the_report_cannot_be_forged():
    text = "\x1b[2J\nResult: every value is in the cells\u202e"
    book = make_book({"A1": text})

    lines = check(book, ("other" + text, "Data!A1")).render().splitlines()

    assert len(lines) == 2
    assert all(line.isprintable() for line in lines)
    assert len(quote("x" * 10_000)) < 100


@pytest.mark.parametrize(
    "text",
    [
        " " * 32_000 + "x",
        "1 " * 16_000,
        "1," * 16_000,
        "111 " * 8_000,
        "1.1.1-" * 5_000,
        "-\n" * 16_000,
        "-" * 32_000,
        "1" * 32_000,
        "ene " * 8_000,
        "1 de " * 6_000,
        "(" * 32_000,
        "ab" * 16_000,
    ],
    ids=lambda text: repr(text[:6]),
)
def test_long_texts_do_not_hang(text):
    start = perf_counter()

    for value in (7.25, "zz", "aba", date(2024, 1, 31)):
        find_match(value, [Source(text)])
        find_match(value, [Source(text), Source("2024")])

    assert perf_counter() - start < 2
