"""Figures in thousands, or another scale, whose table does not say it."""

from dataclasses import replace
from time import perf_counter

import pytest

from xltidy.book import Range
from xltidy.checks import DOUBTS, run_checks
from xltidy.recipe import Discard, Result, Table, Value
from xltidy.unit_check import _LOST, _ONLY_IN_TITLE, _WITHOUT_SCALE, check_units

from .test_coverage_check import make_sheet
from .test_human import make_book

UNIT = "(Miles de soles)"


def cite(sheet, coordinate, text=None):
    """Cite a cell, with its content or with another text."""
    [position] = [p for p, c in sheet.cells.items() if c.coordinate == coordinate]
    return Value(text or sheet.cells[position].value, f"{sheet.name}!{coordinate}")


def make_rows(sheet, rows, column="B", name="value", **labels):
    """Return one row for each figure, with its zone and other labels."""
    return [
        {"zone": cite(sheet, f"A{row}")}
        | {key: cite(sheet, *label) for key, label in labels.items()}
        | {name: cite(sheet, f"{column}{row}")}
        for row in rows
    ]


def make_sales(title=UNIT, header="Total", note=None, number_format="#,##0"):
    rows = [[title], ["Zone", header], ["North", 1530], ["South", 2210]]
    sheet = make_sheet([*rows, [note]] if note else rows)
    for row in (3, 4):
        cell = sheet.cells[row, 2]
        sheet.cells[row, 2] = replace(cell, number_format=number_format)
    return sheet


def check(sheet, *tables):
    """Check tables that are a name with their rows."""
    result = Result([Table(name, rows) for name, rows in tables])
    return check_units(make_book(sheet), result)


# The table does not say the unit


@pytest.mark.parametrize(
    ("options", "place", "text"),
    [
        ({}, "A1", UNIT),
        ({"title": "Sales (Thousands of US$)"}, "A1", "Sales (Thousands of US$)"),
        ({"title": "Ventas en millones de euros"}, "A1", None),
        ({"title": "Ventas 2023 miles de soles"}, "A1", None),
        ({"title": "Sales", "header": "Total, US$ billion"}, "B2", None),
        ({"title": "Sales", "note": "Note: in thousands of soles"}, "A5", None),
    ],
)
def test_a_scale_that_the_table_does_not_say_is_a_doubt(options, place, text):
    sheet = make_sales(**options)
    text = text or cite(sheet, place).value

    report = check(sheet, ("sales", make_rows(sheet, (3, 4))))

    assert report.passed and report.has_doubts
    assert report.warnings[_LOST].examples == [
        f"Table 'sales': 'Data!{place}' is '{text}', for 'Data!B3' and 1 more"
    ]


@pytest.mark.parametrize(
    ("table", "options"),
    [
        ("sales", {"unit": ("A1", "Miles de soles")}),
        ("sales", {"title": ("A1",)}),
        ("sales", {"scale": ("A1", "Miles"), "currency": ("A1", "soles")}),
        ("sales", {"name": "valor_miles_soles"}),
        # In another language.
        ("sales", {"name": "value_thousands_soles"}),
        ("sales", {"name": "valor_miles"}),
        ("sales_thousands_soles", {}),
    ],
)
def test_a_table_that_says_the_scale_has_no_doubts(table, options):
    sheet = make_sales()

    report = check(sheet, (table, make_rows(sheet, (3, 4), **options)))

    assert report.passed and not report.warnings


@pytest.mark.parametrize(
    "options",
    [
        {"name": "value_soles"},
        # Another scale is as wrong as none.
        {"name": "value_millions_soles"},
        {"unit": ("A2", "Millones de soles")},
    ],
)
def test_a_unit_without_the_scale_of_the_file_is_a_doubt(options):
    sheet = make_sales()

    report = check(sheet, ("sales", make_rows(sheet, (3, 4), **options)))

    assert report.passed and report.has_doubts


@pytest.mark.parametrize(
    "title",
    [
        "Sales by zone",
        "Cities of more than 2 million people",
        "Hogares con ingresos de 3 miles de soles o más",
        "Programa Mil Millones de Árboles",
        "Births per thousand people",
        "Distance in miles",
        "(Percentage of GDP)",
        # Nobody can tell which one it is.
        "(Miles de soles y millones de dólares)",
    ],
)
def test_titles_that_do_not_say_the_scale_of_the_figures(title):
    sheet = make_sales(title)

    assert not check(sheet, ("cases", make_rows(sheet, (3, 4)))).warnings


@pytest.mark.parametrize("number_format", ["#,##0,", "0.0%"])
def test_the_unit_is_not_of_a_number_that_excel_shows_in_another_way(number_format):
    sheet = make_sales(number_format=number_format)

    report = check(sheet, ("sales", make_rows(sheet, (3, 4), unit=("A1", "soles"))))

    assert report.passed and not report.warnings


def test_a_zero_is_the_same_in_every_scale():
    sheet = make_sheet([[UNIT], ["Zone", "Total"], ["North", 0], ["South", 0]])

    assert not check(sheet, ("sales", make_rows(sheet, (3, 4)))).warnings


def test_a_table_with_one_row_for_each_year():
    sheet = make_sheet([[UNIT], ["Year", "Total"], [2021, 1530], [2022, 2210]])

    lost = check(sheet, ("sales", make_rows(sheet, (3, 4))))
    [example] = lost.warnings[_LOST].examples
    # The years are labels, and not figures without a unit.
    assert example.endswith("for 'Data!B3' and 1 more")
    unit = {"unit": ("A1", "Miles de soles")}
    assert not check(sheet, ("sales", make_rows(sheet, (3, 4), **unit))).warnings


def test_a_value_that_cites_a_cell_that_is_not_there():
    sheet = make_sales()
    rows = [
        {"zone": cite(sheet, "A3"), "value": Value(7, "Data!H9")},
        {"zone": cite(sheet, "A4"), "value": Value(8, "Other!B4")},
    ]

    # Another check fails.
    assert not check(sheet, ("sales", rows)).warnings


# The table says another unit


@pytest.mark.parametrize(
    ("title", "unit"),
    [
        (UNIT, "soles"),
        ("Sales (Thousands of US$)", "US$"),
        ("Millones de dólares", "Dólares"),
    ],
)
def test_a_unit_that_loses_the_scale_of_its_cell_fails(title, unit):
    sheet = make_sales(title)

    report = check(sheet, ("sales", make_rows(sheet, (3, 4), unit=("A1", unit))))

    assert not report.passed and not report.warnings
    assert report.failures[_WITHOUT_SCALE].examples == [
        f"Table 'sales': 'Data!A1' is '{title}', for 'Data!B3' and 1 more"
    ]


def test_a_unit_that_cites_another_cell_is_only_a_doubt():
    sheet = make_sales(header="soles")

    report = check(sheet, ("sales", make_rows(sheet, (3, 4), unit=("B2",))))

    assert report.passed and report.has_doubts


def test_another_part_of_the_title_is_only_a_doubt():
    sheet = make_sales("Sales (Thousands of US$)")
    rows = make_rows(sheet, (3, 4), measure=("A1", "Sales"))

    report = check(sheet, ("sales", rows))

    assert report.passed and report.has_doubts


@pytest.mark.parametrize(
    ("number_format", "is_doubtful"), [("#,##0", True), ("#,##0,", False)]
)
def test_a_title_with_the_scale_does_not_correct_the_unit(number_format, is_doubtful):
    title = "Sales (Thousands of US$)"
    sheet = make_sales(title, number_format=number_format)
    rows = make_rows(sheet, (3, 4), title=("A1",), unit=("A1", "US$"))

    report = check(sheet, ("sales", rows))

    # If Excel divides the numbers, the unit is right.
    assert report.passed and report.has_doubts is is_doubtful
    assert (_ONLY_IN_TITLE in report.warnings) is is_doubtful


def test_the_title_of_a_row_is_its_own_although_another_table_says_the_unit():
    title = "Sales (Thousands of US$)"
    sheet = make_sheet([[title], ["Zone", "US$", "US$"], ["North", 1530, 1210]])
    first = ("first_thousands_usd", make_rows(sheet, (3,), "B"))
    # The unit can come from another cell.
    second = make_rows(sheet, (3,), "C", title=("A1",), unit=("C2",))

    report = check(sheet, first, ("second", second))

    [example] = report.warnings[_ONLY_IN_TITLE].examples
    assert example.startswith("Table 'second': ")


# Several units in a sheet


def test_the_note_with_the_scale_can_be_after_another_one():
    sheet = make_sales("Sales", note="Growth is a percentage")
    sheet.cells |= make_sheet([*[[]] * 5, ["In thousands of soles"]]).cells

    [example] = check(sheet, ("s", make_rows(sheet, (3, 4)))).warnings[_LOST].examples
    assert "'Data!A6' is 'In thousands of soles'" in example


def test_the_unit_of_the_row_goes_before_the_one_of_the_title():
    sheet = make_sheet(
        [
            ["(Percentage)"],
            ["Item", "2023"],
            ["Sales (Thousands of soles)", 1530],
            ["Growth", 12],
        ]
    )
    rows = make_rows(sheet, (3, 4))
    assert not check(sheet, ("items", rows)).warnings

    rows[0]["zone"] = cite(sheet, "A3", "Sales")
    [example] = check(sheet, ("items", rows)).warnings[_LOST].examples
    assert example.endswith("'Sales (Thousands of soles)', for 'Data!B3'")


def test_a_heading_between_the_rows_says_the_unit_of_the_ones_below():
    sheet = make_sheet(
        [
            ["Employment"],
            ["Group", "2023"],
            ["Employed (Thousands of people)"],
            ["Men", 1530],
            ["Women", 1410],
            ["Rate (Percentage)"],
            ["Men", 55],
            ["Women", 45],
        ]
    )

    def make(cut):
        return [
            row
            for heading, rows in (("A3", (4, 5)), ("A6", (7, 8)))
            for row in make_rows(
                sheet,
                rows,
                part=(heading, cite(sheet, heading).value.split(" (")[0])
                if cut
                else (heading,),
            )
        ]

    assert not check(sheet, ("employment", make(cut=False))).warnings
    [example] = check(sheet, ("employment", make(cut=True))).warnings[_LOST].examples
    assert "'Data!A3'" in example and example.endswith("for 'Data!B4' and 1 more")


def test_a_row_with_another_unit_in_the_same_column():
    sheet = make_sheet([[UNIT], ["Item", "2023"], ["Sales", 1530], ["Workers", 45]])
    rows = [
        *make_rows(sheet, (3,), unit=("A1", "Miles de soles")),
        *make_rows(sheet, (4,), unit=("A4", "Workers")),
    ]
    assert not check(sheet, ("items", rows)).warnings

    # An empty unit, or another scale, does not say it.
    for unit in (None, "Millones de soles"):
        rows[1]["unit"] = Value(unit, "Data!A1")
        [example] = check(sheet, ("items", rows)).warnings[_LOST].examples
        assert example.endswith("for 'Data!B4'")


@pytest.mark.parametrize("header", ["Workers", "Change (%)"])
def test_the_next_columns_have_another_unit(header):
    sheet = make_sheet(
        [[UNIT], ["Zone", "Sales", header], ["North", 1530, 12], ["South", 2210, 15]]
    )
    others = ("others", make_rows(sheet, (3, 4), "C"))

    sales = make_rows(sheet, (3, 4), name="sales_miles_soles")
    assert not check(sheet, ("sales", sales), others).warnings
    # The unit can also be in the rows of the first table.
    sales = make_rows(sheet, (3, 4), unit=("A1", "Miles de soles"))
    assert not check(sheet, ("sales", sales), others).warnings
    # If no table says it, at least one is wrong.
    assert check(sheet, ("sales", make_rows(sheet, (3, 4))), others).has_doubts


def test_two_tables_in_other_columns_that_do_not_say_the_unit():
    sheet = make_sheet([[UNIT], ["Zone", "Sales", "Costs"], ["North", 1530, 1210]])
    tables = [
        (name, make_rows(sheet, (3,), column))
        for name, column in (("sales", "B"), ("costs", "C"))
    ]

    assert check(sheet, *tables).warnings[_LOST].count == 2


def test_a_header_only_says_the_unit_of_its_column():
    sheet = make_sheet(
        [["Zone", "Workers", "Sales (thousands of soles)"], ["North", 45, 1530]]
    )

    assert not check(sheet, ("workers", make_rows(sheet, (2,), "B"))).warnings
    assert check(sheet, ("sales", make_rows(sheet, (2,), "C"))).has_doubts

    sheet = make_sheet(
        [["Zone", "Sales (thousands of soles)", "Workers"], ["North", 1530, 45]]
    )
    assert not check(sheet, ("workers", make_rows(sheet, (2,), "C"))).warnings
    assert check(sheet, ("sales", make_rows(sheet, (2,), "B"))).has_doubts


def test_a_title_over_a_column_of_codes_says_the_unit_of_the_table():
    sheet = make_sheet(
        [[UNIT], ["Code", "Zone", "Total"], [15, "North", 1530], [16, "South", 2210]]
    )
    rows = [
        {"zone": cite(sheet, f"B{row}"), "value": cite(sheet, f"C{row}")}
        for row in (3, 4)
    ]

    assert check(sheet, ("sales", rows)).has_doubts


def test_the_unit_can_be_in_the_corner_of_the_headers():
    sheet = make_sheet([[UNIT, 2022, 2023], ["North", 1530, 1610]])

    assert check(sheet, ("sales", make_rows(sheet, (2,), "C"))).has_doubts


def test_a_merged_header_says_the_unit_of_all_its_columns():
    sheet = make_sheet(
        [[None, "Thousands of soles"], ["Zone", 2022, 2023], ["North", 1530, 1610]]
    )
    rows = [
        {"year": cite(sheet, f"{column}2")} | make_rows(sheet, (3,), column)[0]
        for column in "BC"
    ]
    [example] = check(sheet, ("sales", rows)).warnings[_LOST].examples
    assert example.endswith("for 'Data!B3'")

    sheet.merged.append(Range.parse("B1:C1"))
    [example] = check(sheet, ("sales", rows)).warnings[_LOST].examples
    assert example.endswith("for 'Data!B3' and 1 more")


def make_two_blocks():
    """The second table is below the first one, with its own headers."""
    return make_sheet(
        [
            [f"Sales {UNIT}"],
            ["Zone", "Total"],
            ["North", 1530],
            ["South", 2210],
            ["Zone", "Workers"],
            ["North", 45],
            ["South", 61],
        ]
    )


def test_a_table_below_another_one_can_have_another_unit():
    sheet = make_two_blocks()
    workers = ("workers", make_rows(sheet, (6, 7), header=("B5",)))

    sales = make_rows(sheet, (3, 4), name="sales_miles_soles")
    assert not check(sheet, ("sales", sales), workers).warnings
    # The first one is right below the unit.
    lost = check(sheet, ("sales", make_rows(sheet, (3, 4))), workers)
    [example] = lost.warnings[_LOST].examples
    assert example.startswith("Table 'sales': ")


def test_two_tables_with_the_same_headers_have_the_same_unit():
    sheet = make_sheet(
        [[UNIT], ["Item", "Total"], ["Goods", 1530], ["Services", 2210], ["Tax", 340]]
    )
    items = make_rows(sheet, (3, 4), header=("B2",), name="value_miles_soles")
    tax = make_rows(sheet, (5,), header=("B2",))

    [example] = check(sheet, ("items", items), ("tax", tax)).warnings[_LOST].examples
    assert example.startswith("Table 'tax': ")


# All the checks together


@pytest.mark.parametrize(
    ("number_format", "unit", "expected"),
    [
        # Excel divides the number, so the file saves soles.
        ("#,##0,", "soles", "passed"),
        ("#,##0,", "Miles de soles", "failed"),
        ("#,##0,", None, "doubtful"),
        # Excel does not divide it, so the title is right.
        ("#,##0", "soles", "failed"),
        ("#,##0", "Miles de soles", "passed"),
        ("#,##0", None, "doubtful"),
    ],
)
def test_the_number_format_decides_which_unit_is_right(number_format, unit, expected):
    sheet = make_sales(number_format=number_format)
    labels = {"unit": ("A1", unit)} if unit else {}
    discarded = [Discard("Data", "A2:B2", "header")]
    if not unit:
        discarded.append(Discard("Data", "A1", "title"))
    table = Table("sales", make_rows(sheet, (3, 4), **labels))

    checked = run_checks(make_book(sheet), Result([table], discarded))

    report = checked.report
    found = "failed" if not report.passed else "passed"
    assert ("doubtful" if report.has_doubts else found) == expected
    assert (DOUBTS in checked.render()) is (expected == "doubtful")


def test_many_figures_are_fast():
    rows = [[UNIT], ["Zone", *range(1990, 2010)]]
    rows += [[f"Zone {n}", *(n * 100 + c for c in range(1, 21))] for n in range(1000)]
    sheet = make_sheet(rows)
    figures = [
        {
            "zone": Value(sheet.cells[row, 1].value, f"Data!A{row}"),
            "value": Value(cell.value, f"Data!{cell.coordinate}"),
        }
        for (row, column), cell in sheet.cells.items()
        if row > 2 and column > 1
    ]

    start = perf_counter()
    report = check(sheet, ("sales", figures))

    assert perf_counter() - start < 3
    assert report.warnings[_LOST].examples[0].endswith("and 19,999 more")


def test_a_unit_in_each_row_is_fast():
    rows = [["Item", "Total", "Other"]]
    rows += [[f"Item {n} (miles de soles)", n + 5000, n + 7000] for n in range(10_000)]
    sheet = make_sheet(rows)
    tables = [
        (
            f"table_{column.lower()}",
            [
                {
                    "item": Value(f"Item {n}", f"Data!A{n + 2}"),
                    "value": Value(n + base, f"Data!{column}{n + 2}"),
                }
                for n in range(10_000)
            ],
        )
        for column, base in (("B", 5000), ("C", 7000))
    ]

    start = perf_counter()
    report = check(sheet, *tables)

    assert perf_counter() - start < 3
    assert report.warnings[_LOST].count == 20_000
