"""Rows with the same labels and other figures, if the file tells them apart."""

from dataclasses import replace
from datetime import date
from time import perf_counter

import pytest

from xltidy.book import CellType, Range
from xltidy.checks import DOUBTS, run_checks
from xltidy.lost_labels import _JOINED, _LOST_GROUP, check_lost_labels
from xltidy.recipe import Correction, Discard, Result, Table, Total, Value
from xltidy.repeated_labels import _REPEATED

from .test_coverage_check import make_sheet
from .test_human import make_book


def cite(sheet, coordinate, value=None):
    """Cite a cell, with its content or with another value."""
    [cell] = [c for c in sheet.cells.values() if c.coordinate == coordinate]
    return Value(cell.value if value is None else value, f"{sheet.name}!{coordinate}")


def make_rows(sheet, *rows, names=("zone", "value")):
    """Return rows that cite these cells, such as "A2 B2"."""
    return [
        dict(zip(names, (cite(sheet, c) for c in row.split()), strict=True))
        for row in rows
    ]


def check(sheets, rows, **options):
    sheets = sheets if isinstance(sheets, list) else [sheets]
    result = Result([Table("t", rows)], **options)
    return check_lost_labels(make_book(*sheets), result).warnings


def find_example(warnings):
    assert set(warnings) == {_REPEATED}
    [example] = warnings[_REPEATED].examples
    return example


YEARS = make_sheet([["Zone", 2022, 2023], ["North", 530, 561], ["South", 220, 233]])
GROUPS = make_sheet(
    [["Sector", 2023], ["Farms", 900], ["Corn", 530], ["Other", 370]]
    + [["Mines", 700], ["Copper", 610], ["Other", 90]]
)
for row in (3, 4, 6, 7):
    GROUPS.cells[row, 1] = replace(GROUPS.cells[row, 1], indent=1)
HEADINGS = make_sheet(
    [["Group", 2023], ["Employed"], ["Men", 530], ["Women", 370]]
    + [["Unemployed"], ["Men", 61], ["Women", 72]]
)
MONTHS = make_sheet(
    [[None, 2022, None, 2023], ["Zone", "Jan", "Feb", "Jan", "Feb"]]
    + [["North", 530, 561, 611, 640]]
)
MERGED = make_sheet([])
MERGED.cells = MONTHS.cells
MERGED.merged = [Range.parse("B1:C1"), Range.parse("D1:E1")]
CITIES = make_sheet(
    [["Zone", "City", 2023], ["North", "Lima", 530], ["North", "Ica", 561]]
)


@pytest.mark.parametrize(
    ("sheet", "rows", "expected"),
    [
        (
            YEARS,
            ["A2 B2", "A2 C2", "A3 B3", "A3 C3"],
            "4 of its 4 rows, such as the ones of 'Data!B2' and 'Data!C2': "
            "'Data!B1' is '2022' and 'Data!C1' is '2023'",
        ),
        (
            GROUPS,
            ["A3 B3", "A4 B4", "A6 B6", "A7 B7"],
            "2 of its 4 rows, such as the ones of 'Data!B4' and 'Data!B7': "
            "'Data!A2' is 'Farms' and 'Data!A5' is 'Mines'",
        ),
        (
            HEADINGS,
            ["A3 B3", "A4 B4", "A6 B6", "A7 B7"],
            "4 of its 4 rows, such as the ones of 'Data!B3' and 'Data!B6': "
            "'Data!A2' is 'Employed' and 'Data!A5' is 'Unemployed'",
        ),
        (
            CITIES,
            ["A2 C2", "A3 C3"],
            "2 of its 2 rows, such as the ones of 'Data!C2' and 'Data!C3': "
            "'Data!B2' is 'Lima' and 'Data!B3' is 'Ica'",
        ),
    ],
)
def test_the_message_says_which_cells_tell_the_rows_apart(sheet, rows, expected):
    warnings = check(sheet, make_rows(sheet, *rows))

    assert find_example(warnings) == f"Table 't', {expected}"
    assert warnings[_REPEATED].is_doubtful


@pytest.mark.parametrize("sheet", [MONTHS, MERGED])
def test_a_year_over_several_months(sheet):
    cells = [f"A3 {column}2 {column}3" for column in "BCDE"]
    rows = make_rows(sheet, *cells, names=("zone", "month", "value"))

    # The cells over February are empty, or a part of a merged one.
    for used in (rows, [rows[1], rows[3]]):
        assert "'Data!B1' is '2022' and 'Data!D1' is '2023'" in find_example(
            check(sheet, used)
        )


def test_a_merged_year_without_months():
    sheet = make_sheet([[None, 2022, None, 2023], ["North", 530, 561, 611, 640]])
    sheet.merged = [Range.parse("B1:C1"), Range.parse("D1:E1")]
    assert find_example(check(sheet, make_rows(sheet, "A2 C2", "A2 E2"))).endswith(
        "'Data!E2': 'Data!B1' is '2022' and 'Data!D1' is '2023'"
    )


def test_a_column_that_only_has_a_part_of_the_text():
    sheet = make_sheet([["Zone", "Jan 2022", "Jan 2023"], ["North", 530, 561]])
    rows = [
        {
            "zone": cite(sheet, "A2"),
            "month": cite(sheet, f"{column}1", "Jan"),
            "value": cite(sheet, f"{column}2"),
        }
        for column in "BC"
    ]

    assert "'Jan 2022' and" in find_example(check(sheet, rows))


def join_sheets(titles=("Sales", "Sales")):
    return [
        make_sheet([[title], ["Zone", "Total"], ["North", north]], name)
        for title, name, north in zip(titles, ("2022", "2023"), (530, 561), strict=True)
    ]


def test_each_text_is_shown_once():
    # The title of each block, which is also over its header.
    block = [["Zone", "Total"], ["North", 530]]
    sheet = make_sheet([["Lima"], *block, ["Ica"], *block])
    sheet.cells[6, 2] = replace(sheet.cells[6, 2], value=561)
    example = find_example(check(sheet, make_rows(sheet, "A3 B3", "A6 B6")))
    assert example.endswith("'Data!B6': 'Data!A1' is 'Lima' and 'Data!A4' is 'Ica'")

    # A heading that is also the group of its rows.
    sheet = make_sheet(
        [["Group", 2023], ["Employed"], ["  Men", 530], ["Unemployed"], ["  Men", 61]]
    )
    example = find_example(check(sheet, make_rows(sheet, "A3 B3", "A5 B5")))
    assert example.endswith(
        "'Data!B5': 'Data!A2' is 'Employed' and 'Data!A4' is 'Unemployed'"
    )


def test_a_group_with_spaces_as_the_indent():
    sheet = make_sheet(
        [["Sector", 2023], ["Farms", 900], ["  Other", 370]]
        + [["Mines", 700], ["  Other", 90]]
    )
    assert find_example(check(sheet, make_rows(sheet, "A3 B3", "A5 B5"))).endswith(
        "'Data!B5': 'Data!A2' is 'Farms' and 'Data!A4' is 'Mines'"
    )


def test_a_header_with_another_level():
    sheet = make_sheet(
        [[None, "Sales"], ["Zone", "Total"], ["North", 530]]
        + [["Zone", "Total"], ["North", 561]]
    )
    assert find_example(check(sheet, make_rows(sheet, "A3 B3", "A5 B5"))).endswith(
        ": 'Data!B1' is 'Sales', only for 'Data!B3'"
    )


def test_it_shows_only_some_of_the_texts():
    sheet = make_sheet(
        [[None], ["North", "a", "b", "c", "d", 530], ["North", "e", "f", "g", "h", 561]]
    )
    example = find_example(check(sheet, make_rows(sheet, "A2 F2", "A3 F3")))
    # The nearest ones to the figure.
    assert [text in example for text in ("'a'", "'b'", "'c'", "'d'")] == [
        False,
        True,
        True,
        True,
    ]


def test_the_table_with_more_rows_goes_first():
    small, large = (
        Table(name, make_rows(YEARS, *cells))
        for name, cells in (
            ("small", ["A2 B2", "A2 C2"]),
            ("large", ["A2 B2", "A2 C2", "A3 B3", "A3 C3"]),
        )
    )
    warnings = check_lost_labels(make_book(YEARS), Result([small, large])).warnings
    assert ["large" in text for text in warnings[_REPEATED].examples] == [True, False]


def test_the_name_of_the_sheet():
    sheets = join_sheets()
    rows = [row for sheet in sheets for row in make_rows(sheet, "A3 B3")]

    assert find_example(check(sheets, rows)).endswith(
        "'2022!B3' and '2023!B3': their sheets are '2022' and '2023'"
    )
    for sheet, row in zip(sheets, rows, strict=True):
        row["year"] = Value(int(sheet.name), f"sheet:{sheet.name}")
    assert not check(sheets, rows)


def test_a_group_that_is_written_once():
    sheet = make_sheet(
        [["Region", "Kind", "Item", "Total"], ["Lima", "Farms", "Corn", 530]]
        + [[None, None, "Other", 370], [None, "Mines", "Other", 90]]
        + [["Ica", "Farms", "Corn", 210], [None, None, "Other", 140]]
    )
    rows = make_rows(sheet, "C3 D3", "C6 D6")
    assert "'Data!A2' is 'Lima' and 'Data!A5' is 'Ica'" in find_example(
        check(sheet, rows)
    )
    rows = make_rows(sheet, "C3 D3", "C4 D4")
    assert "'Data!B2' is 'Farms' and 'Data!B4' is 'Mines'" in find_example(
        check(sheet, rows)
    )


def test_a_text_that_only_one_row_has():
    sheet = make_sheet(
        [["Zone", 2023], ["Other", 370], ["Mines", 700], ["Other", 90]], "S"
    )
    sheet.cells[4, 1] = replace(sheet.cells[4, 1], indent=1)

    assert find_example(check(sheet, make_rows(sheet, "A2 B2", "A4 B4"))).endswith(
        ": 'S!A3' is 'Mines', only for 'S!B4'"
    )


# One cause has one doubt


def test_sheets_with_other_titles_have_only_that_doubt():
    sheets = join_sheets(("Volume", "Prices"))
    rows = [row for sheet in sheets for row in make_rows(sheet, "A3 B3")]
    assert set(check(sheets, rows)) == {_JOINED}


def test_joined_sheets_that_also_lose_the_year():
    sheets = [
        make_sheet([[title], ["Zone", 2022, 2023], ["North", first, first + 31]], name)
        for title, name, first in (("Volume", "A", 530), ("Prices", "B", 611))
    ]
    rows = [row for sheet in sheets for row in make_rows(sheet, "A3 B3", "A3 C3")]

    warnings = check(sheets, rows)
    assert set(warnings) == {_JOINED, _REPEATED}
    assert "'A!B2' is '2022' and 'A!C2' is '2023'" in warnings[_REPEATED].examples[0]


def test_parts_of_a_total_have_only_one_doubt():
    totals = [Total("Data!B2", "Data!B3:B4"), Total("Data!B5", "Data!B6:B7")]
    parts = ["A3 B3", "A4 B4", "A6 B6", "A7 B7"]
    rows = make_rows(GROUPS, *parts)

    assert set(check(GROUPS, rows, totals=totals)) == {_LOST_GROUP}

    # Without their own names, the group is not enough.
    rows = [{"value": row["value"]} for row in rows]
    example = find_example(check(GROUPS, rows, totals=totals))
    assert "'Data!A3' is 'Corn' and 'Data!A4' is 'Other'" in example


def test_a_group_and_another_label_have_a_doubt_each():
    sheet = make_sheet(
        [["Sector", None, 2022, 2023], ["Farms", None, 900, 910]]
        + [["Corn", "Lima", 530, 540], ["Other", "Lima", 370, 380]]
        + [
            ["Mines", None, 700, 711],
            ["Corn", "Ica", 610, 620],
            ["Other", "Ica", 90, 91],
        ]
    )
    for row in (3, 4, 6, 7):
        sheet.cells[row, 1] = replace(sheet.cells[row, 1], indent=1)
    totals = [
        Total(f"Data!{column}{row}", f"Data!{column}{row + 1}:{column}{row + 2}")
        for row in (2, 5)
        for column in "CD"
    ]
    items = [f"A{row} {column}{row}" for row in (3, 4, 6, 7) for column in "CD"]
    years = [
        f"A{row} {column}1 {column}{row}" for row in (3, 4, 6, 7) for column in "CD"
    ]
    lost_year = check(sheet, make_rows(sheet, *items), totals=totals)
    lost_city = check(
        sheet, make_rows(sheet, *years, names=("item", "year", "value")), totals=totals
    )

    assert set(lost_year) == set(lost_city) == {_LOST_GROUP, _REPEATED}
    assert "'2022' and 'Data!D1' is '2023'" in lost_year[_REPEATED].examples[0]
    # The group has its own doubt, so this one only shows the city.
    assert (
        lost_city[_REPEATED]
        .examples[0]
        .endswith("'Data!C6': 'Data!B3' is 'Lima' and 'Data!B6' is 'Ica'")
    )


def test_groups_with_one_part():
    sheet = make_sheet(
        [["Sector", 2023], ["Farms", 530], ["Other", 530], ["Mines", 90], ["Other", 90]]
    )
    for row in (3, 5):
        sheet.cells[row, 1] = replace(sheet.cells[row, 1], indent=1)
    rows = make_rows(sheet, "A3 B3", "A5 B5")
    totals = [Total("Data!B2", "Data!B3"), Total("Data!B4", "Data!B5")]
    assert set(check(sheet, rows, totals=totals)) == {_LOST_GROUP}


# Nothing tells them apart, or the table says it


@pytest.mark.parametrize(
    ("rows", "cells"),
    [
        # Two sales of a day.
        (
            [["Day", "Item", "Amount"], ["Mon", "Bread", 1250], ["Mon", "Bread", 2310]],
            ["A2 B2 C2", "A3 B3 C3"],
        ),
        # The day is written once.
        (
            [["Day", "Item", "Amount"], ["Mon", "Bread", 1250], [None, "Bread", 2310]],
            ["A2 B2 C2", "A2 B3 C3"],
        ),
        # Figures that look like a year, and numbers that the file saves as text.
        (
            [["Day", "Item", "Amount"], ["Mon", "Bread", 1990], ["Mon", "Bread", 2010]]
            + [["Mon", "Bread", 1250]],
            ["A2 B2 C2", "A3 B3 C3", "A4 B4 C4"],
        ),
        # A total that looks like a year is between them.
        (
            [["Day", "Item", "Amount", "Tax"], ["Mon", "Bread", 750, 135]]
            + [["Total", None, 2010, 361], ["Mon", "Bread", 1250, 225]],
            ["A2 B2 C2", "A4 B4 C4"],
        ),
        # Only a number, or a mark, tells them apart.
        (
            [["Day", "N", "Item", "Amount"], ["Mon", 1, "Bread", 1250]]
            + [["Mon", 2, "Bread", 2310], ["Mon", "...", "Bread", 990]],
            ["A2 C2 D2", "A3 C3 D3", "A4 C4 D4"],
        ),
        # The same text in another way.
        (
            [["Day", "Item", "Shop", "Amount"], ["Mon", "Bread", "North", 1250]]
            + [["Mon", "Bread", " NORTH ", 2310]],
            ["A2 B2 D2", "A3 B3 D3"],
        ),
        # A row without its figure is not a title, and it is not over the next ones.
        (
            [["Day", "Item", "Amount", "Units"], ["Mon", "Bread", 1250, 1]]
            + [["Tue", "Milk", None, 3], ["Mon", "Bread", 2310, 2]],
            ["A2 B2 C2", "A4 B4 C4"],
        ),
        (
            [["Day", "Item", "Amount", "Item", "Amount"]]
            + [["Mon", "Bread", 5, "Bread", 1250], ["Mon", "Bread", 7, "Milk"]]
            + [["Day", "Item", "Amount", "Item", "Amount"]]
            + [["Mon", "Bread", 5, "Bread", 2310]],
            ["A2 D2 E2", "A5 D5 E5"],
        ),
        # Neither is a text of another column without a header below it.
        (
            [[None, None, None, "Part 1"], ["Mon", "Bread", 7, None, 990]]
            + [[None, None, None, None, "Amount"], ["Mon", "Bread", 7, None, 1250]]
            + [[None, None, None, None, "Amount"], ["Mon", "Bread", 7, None, 2310]],
            ["A4 B4 E4", "A6 B6 E6"],
        ),
        # The first header has another name in each block.
        (
            [["Day", "Item", "Amount"], ["Mon", "Bread", 1250]]
            + [["Date", "Item", "Amount"], ["Mon", "Bread", 2310]],
            ["A2 B2 C2", "A4 B4 C4"],
        ),
        # A number that the file saves as text.
        (
            [["Day", "Item", "Tax", "Amount"], ["Mon", "Bread", "1,250", 530]]
            + [["Mon", "Bread", "2,310", 540]],
            ["A2 B2 D2", "A3 B3 D3"],
        ),
        # Two blocks with the same header.
        (
            [["Day", "Item", "Amount"], ["Mon", "Bread", 1250]]
            + [["Day", "Item", "Amount"], ["Mon", "Bread", 2310]],
            ["A2 B2 C2", "A4 B4 C4"],
        ),
    ],
)
def test_a_list_can_repeat_its_labels(rows, cells):
    sheet = make_sheet(rows)
    assert not check(sheet, make_rows(sheet, *cells, names=("day", "item", "amount")))


def test_figures_of_the_table_are_not_labels():
    # They look like a year, and are next to the others.
    sheet = make_sheet(
        [["Item", "Sales", "Costs"], ["Bread", 1990, 530], ["Bread", 2010, 610]]
    )
    cells = [f"A{row} {column}1 {column}{row}" for row in (2, 3) for column in "BC"]
    assert not check(sheet, make_rows(sheet, *cells, names=("item", "what", "value")))

    # The file saves them as text.
    sheet = make_sheet([["Item", "Amount"], ["Bread", "1,250"], ["Bread", "2,310"]])
    rows = [
        {"item": cite(sheet, f"A{row}"), "amount": cite(sheet, f"B{row}", number)}
        for row, number in ((2, 1250), (3, 2310))
    ]
    assert not check(sheet, rows)


def test_a_header_that_the_file_writes_once():
    sheet = make_sheet([["Zone", 2022], ["North", 530, 561], ["Lima", 220, 233]])
    rows = [
        {"zone": cite(sheet, "A2"), "year": cite(sheet, "B1"), "value": cite(sheet, c)}
        for c in ("B2", "C2")
    ]
    assert not check(sheet, rows)
    # It is not what tells them apart either.
    rows[1]["value"] = cite(sheet, "C3")
    assert find_example(check(sheet, rows)).endswith(
        "'Data!C3': 'Data!A2' is 'North' and 'Data!A3' is 'Lima'"
    )


def test_a_table_that_says_everything():
    cells = [f"A{row} {column}1 {column}{row}" for row in (2, 3) for column in "BC"]
    assert not check(YEARS, make_rows(YEARS, *cells, names=("zone", "year", "value")))
    # Without the title of the sheet, but with other labels in each row.
    assert not check(YEARS, make_rows(YEARS, "A2 B2", "A3 B3"))


def test_a_year_that_a_number_or_a_date_says():
    sheet = make_sheet([["Year", "Total"], [2022, 530], [2023, 561], [2024, 575]])
    cells = ["A2 B2", "A3 B3", "A4 B4"]
    assert not check(sheet, make_rows(sheet, *cells, names=("year", "value")))

    rows = [{"what": cite(sheet, "B1"), "value": cite(sheet, f"B{r}")} for r in (2, 3)]
    assert "'Data!A2' is '2022' and 'Data!A3' is '2023'" in find_example(
        check(sheet, rows)
    )
    for row, year in ((2, 2022.0), (3, date(2023, 1, 31))):
        kind = CellType.NUMBER if isinstance(year, float) else CellType.DATE
        sheet.cells[row, 1] = replace(sheet.cells[row, 1], value=year, type=kind)
    assert "'2022' and 'Data!A3' is '2023-01-31'" in find_example(check(sheet, rows))


@pytest.mark.parametrize("names", [("code", "value"), ("value", "code")])
def test_a_code_is_a_label(names):
    sheet = make_sheet(
        [["Code", "Product", 2023], [300490, "Vaccines", 530], [300491, "Serums", 561]]
    )
    cells = {"code": "A", "value": "C"}
    rows = make_rows(
        sheet, *(" ".join(f"{cells[n]}{r}" for n in names) for r in (2, 3)), names=names
    )
    assert not check(sheet, rows)


def test_a_year_after_another_label():
    # The recipe discards the shop, and the year is enough.
    sheet = make_sheet(
        [["Zone", "Year", "Shop", "Total"], ["North", 2022, "A", 530]]
        + [["North", 2023, "B", 561]]
    )
    rows = make_rows(sheet, "A2 D2 B2", "A3 D3 B3", names=("zone", "value", "year"))
    assert not check(sheet, rows)


@pytest.mark.parametrize("first", ["Lima", 2022])
def test_two_measures_are_not_a_code(first):
    second = "Ica" if first == "Lima" else 2023
    sheet = make_sheet(
        [["What", "Sales", "Costs"], [first, 530, 410], [second, 561, 470]]
    )
    rows = make_rows(sheet, "B2 C2", "B3 C3", names=("sales", "costs"))
    assert f"'Data!A2' is '{first}' and 'Data!A3' is '{second}'" in find_example(
        check(sheet, rows)
    )


def test_a_text_that_the_recipe_corrects():
    sheet = make_sheet(
        [["Kind", "Item", "Total"], ["A", "CA\u00a5A", 530], ["A", "CA\u00d1A", 561]]
    )
    rows = make_rows(sheet, "A2 C2", "A3 C3")
    assert _REPEATED in check(sheet, rows)
    assert not check(sheet, rows, corrections=[Correction("\u00a5", "\u00d1")])


def test_the_result_says_that_something_may_be_wrong():
    rows = make_rows(YEARS, "A2 B2", "A2 C2", "A3 B3", "A3 C3")
    result = Result([Table("t", rows)], [Discard("Data", "A1:C1", "header")])

    checked = run_checks(make_book(YEARS), result)
    assert checked.report.passed
    assert f"Result: passed. {DOUBTS}" in checked.render()
    assert f"Warning: {_REPEATED}" in checked.render()


# Files of any size


@pytest.mark.parametrize("has_shop", [True, False])
def test_it_is_fast_with_many_rows(has_shop):
    count = 20_000
    sheet = make_sheet(
        [["Day", "Shop", "Item", "Amount"]]
        + [
            ["Mon", f"Shop {row}" if has_shop else None, "Bread", 3000 + row]
            for row in range(count)
        ]
    )
    rows = [
        {
            "day": Value("Mon", f"Data!A{row}"),
            "item": Value("Bread", f"Data!C{row}"),
            "amount": Value(sheet.cells[row, 4].value, f"Data!D{row}"),
        }
        for row in range(2, count + 2)
    ]

    start = perf_counter()
    warnings = check(sheet, rows)
    assert perf_counter() - start < 5
    assert (_REPEATED in warnings) is has_shop


def test_it_is_fast_with_many_columns():
    columns = 150
    sheet = make_sheet(
        [["Zone", *(f"Item {c}" for c in range(columns))]]
        + [["North", *(3000 + r * 200 + c for c in range(columns))] for r in range(150)]
    )
    rows = [
        {"zone": Value("North", f"Data!A{row}"), "value": Value(cell.value, cell_name)}
        for (row, column), cell in sheet.cells.items()
        if row > 1 and column > 1 and (cell_name := f"Data!{cell.coordinate}")
    ]

    start = perf_counter()
    assert _REPEATED in check(sheet, rows)
    assert perf_counter() - start < 5
