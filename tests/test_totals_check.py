from time import perf_counter

import pytest
import xlsxwriter
from typer.testing import CliRunner

from xltidy.book import Book, Cell, CellType, Sheet
from xltidy.cli import app
from xltidy.detect import FileType
from xltidy.recipe import Result, Table, Total, Value
from xltidy.totals_check import (
    _MISSING,
    _NO_FIGURE,
    _NONE,
    _UNDECLARED,
    CHECK_NAME,
    check_totals,
)

from .test_coverage_check import examples, make_sheet
from .test_program import RECIPE


def check(sheets, *totals):
    sheets = [sheets] if isinstance(sheets, Sheet) else sheets
    table = Table("t", [{"a": Value("report.xlsx", "file:report.xlsx")}])
    book = Book("report.xlsx", FileType.XLSX, sheets)
    return check_totals(book, Result([table], [], list(totals))).report


def check_column(*values, tolerance=0):
    """Check a column whose last value is the total of the rest."""
    last = len(values)
    total = Total(f"Data!A{last}", f"Data!A1:A{last - 1}", tolerance)
    return check(make_sheet([[value] for value in values]), total)


@pytest.mark.parametrize(
    "values",
    [
        (10, 5, 15),
        (-3, 5, 2),
        (0, 0, 0),
        (0.1, 0.2, 0.3),
        (0.1,) * 10 + (1,),
        # From a real file: Excel saved its own floating-point error.
        (950670768.771, 0.001, 950670768.7719998),
        # From another one, with percentages that Excel calculated.
        (-0.871532107433286, -0.0969107611366391, -0.968442868569921),
        (1e308, 1e308, -1e308, 1e308),
        ("1,234", "1,000", "2,234"),
        ("1.234,5", "1.000", "2.234,5"),
        ("(100)", "S/ 300", 200),
        ("1 234", 1, "1 235"),
    ],
)
def test_correct_totals(values):
    report = check_column(*values)

    assert report.passed
    assert not report.warnings
    assert report.checks == {CHECK_NAME: "Passed: 1 of 1 totals"}


def test_a_wrong_total_fails_and_shows_the_figures():
    report = check_column(1000, 5.5, 1015.5)

    assert not report.passed
    assert report.checks == {CHECK_NAME: "Failed"}
    assert examples(report.failures) == [
        "'Data!A3' has 1,015.5, and its 2 parts add up to 1,005.5. "
        "The difference is 10, 1.0% of the figure"
    ]


def test_a_small_error_in_a_large_figure_is_found():
    assert not check_column(950670768.77, 0.01, 950670768.79).passed


def test_a_rounding_difference_needs_a_tolerance():
    values = (10.3, 10.3, 10.3, 31)

    report = check_column(*values)
    assert "Rounding can explain it: use a tolerance of 0.1" in report.render()
    assert not report.passed

    report = check_column(*values, tolerance=0.1)
    assert report.passed
    assert not report.warnings


def test_a_tolerance_that_hides_an_error_warns():
    report = check_column(10, 10, 25, tolerance=100)

    assert report.passed
    assert "rounding cannot explain it" in report.render()
    assert "The difference is 5, 20.0% of the figure." in report.render()
    assert "Rounding explains up to 1.5" in report.render()
    assert report.has_doubts
    assert report.checks[CHECK_NAME].endswith("1 totals, 1 with an accepted difference")


def test_a_tiny_difference_warns_without_doubts():
    report = check_column(1_000_005, 1_000_001, 2_000_001, tolerance=100)

    assert "The difference is -5. " in report.render()
    assert not report.has_doubts


def test_the_largest_differences_go_first():
    # Of 5 in a million, of 90 in 100, of 5 in 100 and of 5 in 1,000.
    rows = [[1_000_005, 1_000_001], [100, 10], [100, 95], *[[1006, 1001]] * 9]
    totals = [Total(f"Data!A{n}", f"Data!B{n}", 100) for n in range(1, len(rows) + 1)]

    report = check(make_sheet(rows), *totals)

    [finding] = report.warnings.values()
    assert finding.count == 12
    assert [text.split("'")[1] for text in finding.examples] == [
        *("Data!A2", "Data!A3", "Data!A4", "Data!A5", "Data!A6")
    ]
    assert "90.0% of the figure" in finding.examples[0]


def test_a_large_tolerance_that_is_not_needed_says_nothing():
    assert not check_column(10, 10, 20, tolerance=100).warnings


def test_figures_in_thousands_round_to_thousands():
    assert not check_column(12000, 13000, 26000, tolerance=1000).warnings


@pytest.mark.parametrize("missing", ["n.d.", None, "see note", " "])
def test_parts_without_a_number(missing):
    report = check_column(10, missing, 5, 20)

    # It may be right: nobody knows how much is missing.
    assert report.passed
    assert "cannot be verified" in report.render()
    assert (
        "The difference is 5, 25.0% of the figure. Without a number: "
        in report.render()
    )
    assert report.checks == {CHECK_NAME: "Not checked: 0 of 1 totals"}


def test_parts_without_a_number_do_not_matter_if_the_rest_adds_up():
    report = check_column(10, None, "-", 5, 15)

    assert report.passed
    assert not report.warnings


def test_parts_without_any_number_are_never_right():
    report = check_column("n.d.", None, 0)

    assert "cannot be verified" in report.render()


def test_a_formula_without_a_result():
    sheet = make_sheet([[10], [None], [15]])
    sheet.cells[2, 1] = Cell(2, 1, None, CellType.NOT_CALCULATED)

    report = check(sheet, Total("Data!A3", "Data!A1:A2"))

    assert "A2 has a formula without a result" in report.render()


def test_no_totals_declared():
    report = check(make_sheet([[1]]))

    assert report.passed
    [line] = report.render().splitlines()
    assert line.startswith("Warning: The recipe declares no totals. If")
    assert report.checks[CHECK_NAME].startswith("Not checked")


@pytest.mark.parametrize("total", ["Data!A1", "Data!B9", "Data!B1"])
def test_a_total_without_a_number_fails(total):
    report = check(make_sheet([["Lima", True], [1]]), Total(total, "Data!A2"))

    assert "declares a total in a cell without a number" in report.render()
    assert not report.passed


def test_a_total_cannot_be_its_own_part():
    # It would add up if the rest were zero.
    report = check(make_sheet([[0], [7]]), Total("Data!A2", "Data!A1:A2"))

    assert "one of its own parts" in report.render()
    assert not report.passed


@pytest.mark.parametrize(
    "total", [Total("Other!A1", "Data!A1"), Total("Data!A1", "Other!A1")]
)
def test_a_sheet_that_does_not_exist_fails(total):
    report = check(make_sheet([[1]]), total)

    assert "sheet that is not in the file" in report.render()
    assert not report.passed


def test_parts_in_several_places():
    sheets = [make_sheet([[1, 2], [3, 4]]), make_sheet([[10]], "Other")]

    assert check(sheets, Total("Other!A1", ["Data!A1:B1", "Data!A2", "Data!B2"])).passed
    # A cell in two ranges counts once, and is not an empty part.
    assert check(sheets, Total("Other!A1", ["Data!A1:B2", "Data!A2:B2"])).passed
    report = check(sheets, Total("Other!A1", ["Data!A1:B1", "Data!B1"]))
    assert not report.passed


def test_hidden_parts_are_added_and_mentioned():
    sheet = make_sheet([[1], [2], [3]], hidden_rows={2})

    assert check(sheet, Total("Data!A3", "Data!A1:A2")).passed
    sheet = make_sheet([[1], [2], [1]], hidden_rows={2})
    report = check(sheet, Total("Data!A3", "Data!A1:A2"))
    assert "1 of its parts are hidden" in report.render()


def test_whole_columns_are_fast():
    sheet = make_sheet([[1, 2]] * 20_000)
    totals = [Total("Data!B1", "Data!A1:A1048576")] * 20
    start = perf_counter()

    report = check(sheet, *totals)

    assert perf_counter() - start < 5
    assert "1,028,576 empty" in report.render()


def test_names_cannot_control_the_terminal():
    sheet = make_sheet([["\x1b[2J\nx"], [1], [5]], "D\x1b[2J")

    text = check(sheet, Total("D\x1b[2J!A3", "D\x1b[2J!A1:A2")).render()

    assert "\x1b" not in text
    assert len(text.splitlines()) == 2


# The command.


def test_convert_saves_nothing_if_a_total_is_wrong(tmp_path):
    file = tmp_path / "report.xlsx"
    with xlsxwriter.Workbook(file) as workbook:
        workbook.add_worksheet().write_column("A1", ["Region", 1, 2, 4])
    recipe = tmp_path / "recipe.py"
    recipe.write_text(
        RECIPE.replace("Result, Table", "Discard, Result, Table, Total").replace(
            "[row])]",
            '[row])], [Discard("Sheet1", "A2:A4", "x")], '
            '[Total("Sheet1!A4", "Sheet1!A2:A3")]',
        )
    )

    result = CliRunner().invoke(
        app, ["convert", str(file), "--recipe", str(recipe), "--ai"]
    )

    assert result.exit_code == 1
    assert "'Sheet1!A4' has 4, and its 2 parts add up to 3" in result.stdout
    assert "Nothing was saved" in result.stdout
    assert not list(tmp_path.glob("*tidy*"))


# Two zones with their cities, and totals at the end of each row and column.
SALES = [
    ["City", "Jan", "Feb", "Mar", "Total"],
    ["Coast", 13, 25, 37, 75],
    ["Lima", 11, 21, 31, 63],
    ["Ica", 2, 4, 6, 12],
    ["Andes", 57, 108, 159, 324],
    ["Cusco", 50, 100, 150, 300],
    ["Puno", 7, 8, 9, 24],
    ["Total", 70, 133, 196, 399],
]
CITIES = (3, 4, 6, 7)


def check_sales(columns, *totals, rows=SALES, cities=CITIES):
    """Check a recipe that has the cities in its table, but only those months."""
    used = [f"Data!{column}{row}" for row in cities for column in columns]
    table = Table("t", [{"sales": Value(origin, origin)} for origin in used])
    book = Book("report.xlsx", FileType.XLSX, [make_sheet(rows)])
    return check_totals(book, Result([table], [], list(totals))).report


CITY_TOTALS = [Total(f"Data!E{row}", f"Data!B{row}:D{row}") for row in CITIES]
MONTH_TOTALS = [
    Total(f"Data!{column}{total}", [f"Data!{column}{part}" for part in parts])
    for column in "CD"
    for total, parts in ((2, (3, 4)), (5, (6, 7)), (8, (2, 5)))
]


@pytest.mark.parametrize(
    "totals",
    [
        # They include January, so they add up.
        CITY_TOTALS,
        # They say nothing about January, and the recipe does not declare the others.
        MONTH_TOTALS,
        [],
    ],
)
def test_a_total_shows_the_figures_that_no_table_has(totals):
    report = check_sales("CD", *totals)

    assert report.passed and report.has_doubts
    assert report.warnings[_MISSING].examples == [
        "'Data', column B ('Jan'), from B3: 4 numbers. The total 'Data!E3' ('Lima') "
        "has 63, and its other parts add up to 52. The difference is 11"
    ]


def test_a_total_shows_a_missing_row():
    report = check_sales("BCD", cities=(3, 4, 6))

    assert "'Data', row 7 ('Puno'), from B7: 3 numbers." in report.render()


@pytest.mark.parametrize("totals", [CITY_TOTALS, MONTH_TOTALS])
def test_other_totals_do_not_look_like_missing_figures(totals):
    assert not check_sales("BCD", *totals).warnings


def test_the_file_has_totals_and_the_recipe_declares_none():
    report = check_sales("BCD")

    assert list(report.warnings) == [_UNDECLARED]
    assert report.has_doubts
    assert report.warnings[_UNDECLARED].examples[0] == (
        "'Data!B2' is the sum of 2 numbers, from B3 to B4"
    )
    assert report.checks[CHECK_NAME].startswith("Not checked")


@pytest.mark.parametrize(
    "rows",
    [
        [["a", 1, 2, 4], ["b", 3, 5, 9]],
        # One can be by chance.
        [["a", 1, 2, 3], ["b", 3, 5, 9]],
        # The same figure twice is not a total.
        [["a", 5, "", 5], ["b", 7, "", 7]],
    ],
)
def test_numbers_that_are_not_totals(rows):
    report = check_sales("BC", rows=rows, cities=(1, 2))

    assert list(report.warnings) == [_NONE] and not report.has_doubts


def test_a_table_that_is_not_used_has_its_own_totals():
    # Nothing says that those figures belong to the table of the recipe.
    aside = [[*row, None, 1, 2, 3] for row in SALES]

    assert _MISSING not in check_sales("BCD", rows=aside).warnings


def test_many_numbers_without_totals_are_fast():
    rows = [[(r * 7919 + c * 104729) % 9973 for c in range(40)] for r in range(1500)]
    start = perf_counter()

    check_sales("A", rows=rows, cities=(1,))

    assert perf_counter() - start < 5


FILLER = -999999.999


def test_a_total_that_is_missing_is_not_compared():
    # From a real file: every figure is missing, also the ones of the totals.
    sheet = make_sheet([[FILLER, FILLER], [FILLER, FILLER], [FILLER, FILLER]])

    report = check(
        sheet, Total("Data!A3", "Data!A1:A2"), Total("Data!B3", "Data!B1:B2")
    )

    assert report.passed and not report.has_doubts
    assert report.warnings[_NO_FIGURE].count == 2
    assert report.warnings[_NO_FIGURE].examples[0] == "'Data!A3' has -999999.999"
    assert report.checks == {CHECK_NAME: "Not checked: 0 of 2 totals"}


def test_a_total_with_some_missing_parts_cannot_be_verified():
    report = check_column(10, FILLER, 5, FILLER, 20)

    assert report.passed
    assert (
        "'Data!A5' has 20, and its 2 parts add up to 15. The difference is 5, 25.0% "
        "of the figure. Without a number: A2 has -999999.999, which may stand for "
        "missing data, A4 has -999999.999, which may stand for missing data"
    ) in report.render()


def test_missing_parts_do_not_matter_if_the_rest_adds_up():
    report = check_column(10, FILLER, 5, FILLER, 15)

    assert report.passed and not report.warnings


def test_a_negative_figure_of_nines_can_be_a_figure():
    # It repeats, so it may stand for missing data, but the total says that it does not.
    assert not check_column(-99, 200, -99, 2).warnings
    assert not check(
        make_sheet([[-99, 1, -100], [-99, 0, 0]]), Total("Data!A1", "Data!B1:C1")
    ).warnings


def test_a_wrong_total_still_fails_in_a_file_with_missing_figures():
    sheet = make_sheet([[FILLER, 10], [FILLER, 5], [FILLER, 16]])

    report = check(
        sheet, Total("Data!A3", "Data!A1:A2"), Total("Data!B3", "Data!B1:B2")
    )

    assert not report.passed
    assert "'Data!B3' has 16, and its 2 parts add up to 15" in report.render()


def test_a_number_of_nines_that_does_not_repeat_is_a_figure():
    assert not check_column(10, 5, FILLER).passed


def test_a_discarded_missing_figure_is_not_a_lost_one():
    # The total of Lima adds up without February, which nobody has.
    rows = [["City", "Jan", "Feb", "Mar", "Total"], ["Lima", 11, FILLER, 31, 42]]
    rows.append(["Ica", 2, FILLER, 6, 8])
    totals = [Total(f"Data!E{row}", f"Data!B{row}:D{row}") for row in (2, 3)]

    assert not check_sales("BD", *totals, rows=rows, cities=(2, 3)).warnings


def test_the_sum_of_missing_figures_is_not_a_total_of_the_file():
    rows = [["City", "Jan", "Feb"], *([name, FILLER, FILLER] for name in "abc")]
    rows.append(["Total", 3 * FILLER, 3 * FILLER])

    report = check_sales("BC", rows=rows, cities=(2, 3, 4))

    assert list(report.warnings) == [_NONE]


# The total of the country has a subtotal and two rows that are data.
GDP = [
    ["Region", 2023, 2024],
    ["Lima", 40, 50],
    ["Ica", 5, 6],
    ["Value added", 45, 56],
    ["Taxes", 4, 3],
    ["Duties", 1, 2],
    ["GDP", 50, 61],
]
GDP_TOTALS = [
    Total(f"Data!{column}{total}", [f"Data!{column}{part}" for part in parts])
    for column in "BC"
    for total, parts in ((4, (2, 3)), (7, (4, 5, 6)))
]


@pytest.mark.parametrize("totals", [GDP_TOTALS, []])
def test_a_total_shows_the_missing_rows_next_to_a_subtotal(totals):
    report = check_sales("BC", *totals, rows=GDP, cities=(2, 3))

    assert report.has_doubts
    assert report.warnings[_MISSING].examples == [
        "'Data', row 5 ('Taxes'), from B5: 2 numbers. The total 'Data!B7' ('GDP') has "
        "50, and its other parts add up to 45. The difference is 5",
        "'Data', row 6 ('Duties'), from B6: 2 numbers. The total 'Data!B7' ('GDP') has "
        "50, and its other parts add up to 45. The difference is 5",
    ]


def test_a_total_of_cells_in_several_places_says_nothing_of_its_column():
    rows = [*GDP, ["Both years", 111, None]]
    totals = [*GDP_TOTALS, Total("Data!B8", ["Data!B7", "Data!C7"])]

    report = check_sales("BC", *totals, rows=rows, cities=(2, 3))

    assert "row 5 ('Taxes'), from B5: 2 numbers." in report.render()


def test_nothing_is_missing_if_the_rows_next_to_a_subtotal_are_in_the_table():
    report = check_sales("BC", *GDP_TOTALS, rows=GDP, cities=(2, 3, 5, 6))

    assert not report.warnings


def test_a_subtotal_of_something_else_says_nothing():
    # The table has the cities, and not the balance next to them.
    aside = [[*row, None, *(row[1:] if i else row)] for i, row in enumerate(GDP)]
    totals = [
        Total(f"Data!{column}{total}", [f"Data!{column}{part}" for part in parts])
        for column in "EF"
        for total, parts in ((4, (2, 3)), (7, (4, 5, 6)))
    ]

    report = check_sales("BC", *totals, rows=aside, cities=(2, 3, 5, 6))

    assert _MISSING not in report.warnings


def test_a_subtotal_that_does_not_add_up_is_not_data():
    # From a real file: a city has no figure in one month, and its zone has the total.
    rows = [list(row) for row in SALES]
    rows[6][2] = "n.d."
    totals = [
        Total(f"Data!{column}{total}", [f"Data!{column}{part}" for part in parts])
        for column in "BCD"
        for total, parts in ((2, (3, 4)), (5, (6, 7)), (8, (2, 5)))
        if (column, total) != ("C", 5)
    ]

    assert not check_sales("BCD", *totals, rows=rows).warnings


def test_a_subtotal_that_does_not_add_up_in_a_row_is_not_data():
    # The same, with the zones as columns: Lima, Ica, Coast, Cusco, Puno, Andes, Total.
    rows = [[1, 2, 3, 4, 5, 9, 12], [6, 7, 13, 8, "n.d.", 17, 30]]
    totals = [
        Total(f"Data!{total}{row}", [f"Data!{part}{row}" for part in parts])
        for row in (1, 2)
        for total, parts in (("C", "AB"), ("F", "DE"), ("G", "CF"))
        if (total, row) != ("F", 2)
    ]

    assert not check_sales("ABDE", *totals, rows=rows, cities=(1, 2)).warnings


def test_a_part_next_to_subtotals_still_warns_if_others_are_in_the_table():
    # The country has two zones and Tacna, which is in the table.
    rows = [["Lima", 1, 2], ["Coast", 1, 2], ["Puno", 3, "n.d."], ["Andes", 3, 40]]
    rows += [["Tacna", 5, 6], ["Total", 9, 48]]
    totals = [Total("Data!C6", ["Data!C2", "Data!C4:C5"])]
    totals += [Total("Data!B6", ["Data!B2", "Data!B4:B5"]), Total("Data!B4", "Data!B3")]
    totals += [Total("Data!B2", "Data!B1"), Total("Data!C2", "Data!C1")]

    report = check_sales("BC", *totals, rows=rows, cities=(1, 3, 5))

    assert "row 4 ('Andes'), from C4: 1 number." in report.render()


def test_a_published_total_higher_than_its_detail_is_not_data():
    # From another one: the last row has more than the cities of the list.
    rows = [["City", "Soles", "Dollars", "Total"], ["Lima", 5, 1, 6], ["Ica", 3, 2, 5]]
    rows.append(["Total", 90, 3, 93])
    totals = [Total(f"Data!D{row}", f"Data!B{row}:C{row}") for row in (2, 3, 4)]
    totals.append(Total("Data!C4", "Data!C2:C3"))

    assert not check_sales("BC", *totals, rows=rows, cities=(2, 3)).warnings


def test_a_long_chain_of_running_totals():
    # Each one adds a row to the one before, and only the first row is in the table.
    count = 3_000
    rows = [[1, 1]] + [[1, row] for row in range(2, count + 1)]
    totals = [
        Total(f"Data!B{row}", [f"Data!B{row - 1}", f"Data!A{row}"])
        for row in range(2, count + 1)
    ]
    table = Table("t", [{"n": Value("Data!B1", "Data!B1")}])
    book = Book("report.xlsx", FileType.XLSX, [make_sheet(rows)])

    report = check_totals(book, Result([table], [], totals)).report

    assert "column A, from A2: 2,999 numbers" in report.render()
