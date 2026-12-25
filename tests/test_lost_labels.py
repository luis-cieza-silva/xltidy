"""What the file says about some figures, and their rows do not."""

import random
from dataclasses import replace
from datetime import date
from time import perf_counter

import pytest

from xltidy.checks import DOUBTS, run_checks
from xltidy.lost_labels import _JOINED, _LOST_GROUP, check_lost_labels
from xltidy.recipe import Discard, Result, Table, Total, Value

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
        ("Ventas con IGV", "Ventas sin IGV", {}),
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
        # An article or a preposition says nothing about the figures.
        ("Ventas de Lima", "Ventas del Callao", {"names": ("Lima", "Callao")}),
        ("Sales of Lima", "Sales in the Coast", {"names": ("Lima", "Coast")}),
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
    assert _JOINED not in check_lost_labels(make_book(*sheets), result).warnings


def test_a_text_that_only_moved_is_in_both_sheets():
    first = make_sheet([["Source: A"], ["In soles"], ["North", 1530]], "1")
    second = make_sheet([["In soles"], ["Source: A"], ["North", 1811]], "2")
    rows = [
        {"zone": Value("North", f"{name}!A3"), "total": Value(total, f"{name}!B3")}
        for name, total in (("1", 1530), ("2", 1811))
    ]

    result = Result([Table("t", rows)])
    assert _JOINED not in check_lost_labels(make_book(first, second), result).warnings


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


# Parts without the name of their total

ZONES = [
    ["Zone", 2022, 2023],
    ["Coast", 1310, 2150],
    ["  Lima", 1100, 1900],
    ["  Ica", 210, 250],
    ["Andes", 5744, 6000],
    ["Total", 7054, 8150],
]
COAST = [Total(f"Data!{c}2", f"Data!{c}3:{c}4") for c in "BC"]
EVERYTHING = [Total(f"Data!{c}6", [f"Data!{c}2", f"Data!{c}5"]) for c in "BC"]


def check_zones(
    zone=None, totals=(*COAST, *EVERYTHING), sheet=None, rows=(3, 4, 5), name=1
):
    """Check a table of places and years. The zone gives the label of each row."""
    sheet = sheet or make_sheet(ZONES)
    table = []
    for row in rows:
        for column, letter in ((name + 1, "ABCD"[name]), (name + 2, "ABCD"[name + 1])):
            value = {
                "place": Value(
                    sheet.cells[row, name].value.strip(),
                    f"Data!{'ABCD'[name - 1]}{row}",
                ),
                "year": Value(sheet.cells[1, column].value, f"Data!{letter}1"),
                "people": Value(sheet.cells[row, column].value, f"Data!{letter}{row}"),
            }
            table.append(value | ({"zone": zone(row)} if zone else {}))
    result = Result([Table("t", table)], [], list(totals))
    return check_lost_labels(make_book(sheet), result)


NOTHING = Value(None, "sheet:Data")


@pytest.mark.parametrize(
    "zone",
    [
        None,
        lambda row: NOTHING,
        lambda row: Value("Data", "sheet:Data"),
        lambda row: NOTHING if row < 5 else Value("Andes", "Data!A5"),
    ],
)
def test_parts_without_their_group_are_a_doubt(zone):
    report = check_zones(zone)

    assert report.passed and report.has_doubts
    assert report.warnings[_LOST_GROUP].examples == [
        "Table 't': 'Lima' and 'Ica' are parts of 'Coast', such as in 'Data!B2'"
    ]


@pytest.mark.parametrize(
    "zone",
    [
        lambda row: Value("Coast", "Data!A2") if row < 5 else Value("Andes", "Data!A5"),
        lambda row: Value("Coast", "Data!A2") if row < 5 else NOTHING,
        # Another cell can have the name of the group.
        lambda row: Value("Seaside" if row < 5 else "Hills", "file:report.xlsx"),
        # A place outside the group can have the same name.
        lambda row: Value("Coast", "Data!A2" if row < 5 else "Data!A5"),
    ],
)
def test_parts_with_their_group(zone):
    assert not check_zones(zone).warnings


def test_the_total_of_the_whole_table_is_not_a_group():
    rows = [
        ["Zone", 2022, 2023],
        ["Total", 30, 50],
        ["  Lima", 10, 20],
        ["  Ica", 20, 30],
    ]
    sheet = make_sheet(rows)
    totals = [Total(f"Data!{c}2", f"Data!{c}3:{c}4") for c in "BC"]

    assert not check_zones(None, totals, sheet, rows=(3, 4)).warnings
    # The same without any label that all the rows have, such as the year.
    table = [
        {"place": Value(place, f"Data!A{row}"), "people": Value(count, f"Data!B{row}")}
        for row, place, count in ((3, "Lima", 10), (4, "Ica", 20))
    ]
    result = Result([Table("t", table)], [], totals)
    assert not check_lost_labels(make_book(sheet), result).warnings


@pytest.mark.parametrize(
    ("totals", "rows"),
    [
        # The table has the total, so it also has its name. Another check looks at it.
        (COAST, (2, 3, 4, 5)),
        # What is added up is not only the rows under the name.
        ([Total("Data!B2", ["Data!B3:B4", "Data!C3"])], (3, 4, 5)),
        ([Total("Data!C5", "Data!B3:B4")], (3, 4, 5)),
        ([Total("Data!B2", "Other!B3:B4")], (3, 4, 5)),
    ],
)
def test_other_totals_do_not_name_a_group(totals, rows):
    assert not check_zones(None, totals, rows=rows).warnings


def test_parts_that_are_not_deeper_than_their_total():
    """The value added is the sum of the places, and not their name."""
    rows = [
        ["Zone", 2022, 2023],
        ["Lima", 10, 20],
        ["Ica", 20, 30],
        ["Value added", 30, 50],
        ["Taxes", 5, 6],
    ]
    totals = [Total(f"Data!{c}4", f"Data!{c}2:{c}3") for c in "BC"]

    assert not check_zones(None, totals, make_sheet(rows), rows=(2, 3, 5)).warnings


def test_a_quarter_can_be_known_from_its_months():
    rows = [
        ["Month", 2022, 2023],
        ["Quarter I", 30, 50],
        ["  January", 10, 20],
        ["  February", 20, 30],
        ["April", 7, 8],
    ]
    totals = [Total(f"Data!{c}2", f"Data!{c}3:{c}4") for c in "BC"]

    assert not check_zones(None, totals, make_sheet(rows)).warnings


def test_a_group_in_the_column_before():
    """A mark next to the label is not another label."""
    rows = [
        [None, "Place", 2022, 2023],
        ["Coast", None, 1310, 2150],
        [None, "Lima", 1100, 1900],
        [None, "Ica", 210, 250],
        [None, "Cusco", 5744, 6000],
        ["Coast", "...", 1310, 2150],
    ]
    for row in (2, 6):
        totals = [Total(f"Data!{c}{row}", f"Data!{c}3:{c}4") for c in "CD"]
        report = check_zones(None, totals, make_sheet(rows), name=2)

        assert "are parts of 'Coast'" in report.render()


def test_the_indent_of_the_cell():
    sheet = make_sheet([[str(row[0]).strip(), *row[1:]] for row in ZONES])
    assert not check_zones(sheet=sheet).warnings

    for row in (3, 4):
        sheet.cells[row, 1] = replace(sheet.cells[row, 1], indent=1)
    assert check_zones(sheet=sheet).has_doubts


def test_a_total_inside_another_one():
    """The parts of a total can be totals that no table has."""
    rows = [
        ["Zone", 2022, 2023],
        ["Coast", 60, 90],
        ["  North", 30, 50],
        ["    Piura", 10, 20],
        ["    Tumbes", 20, 30],
        ["  Lima", 30, 40],
        ["Andes", 7, 8],
    ]
    totals = [
        total
        for c in "BC"
        for total in (
            Total(f"Data!{c}2", [f"Data!{c}3", f"Data!{c}6"]),
            Total(f"Data!{c}3", f"Data!{c}4:{c}5"),
        )
    ]

    report = check_zones(None, totals, make_sheet(rows), rows=(4, 5, 6, 7))
    assert report.warnings[_LOST_GROUP].examples == [
        "Table 't': 'Piura', 'Tumbes' and 'Lima' are parts of 'Coast', such as in "
        "'Data!B2'",
        "Table 't': 'Piura' and 'Tumbes' are parts of 'North', such as in 'Data!B3'",
    ]


def test_one_total_with_other_parts_is_not_a_group():
    """In one of the years, a place has no figure, so the total has fewer parts."""
    sheet = make_sheet(ZONES)
    for row in (3, 4, 5):
        sheet.cells[row, 1] = replace(sheet.cells[row, 1], indent=3)
    totals = [Total("Data!B6", "Data!B3:B4"), Total("Data!C6", "Data!C3:C5")]
    assert check_zones(None, totals, sheet).warnings == {}

    totals[1] = Total("Data!C6", "Data!C3:C4")
    assert check_zones(None, totals, sheet).has_doubts


# Together


def test_check_says_that_labels_may_be_wrong():
    sheet = make_sheet(ZONES)
    places = [Value(sheet.cells[r, 1].value.strip(), f"Data!A{r}") for r in (3, 4, 5)]
    rows = [
        {
            "place": place,
            "year": Value(year, f"Data!{column}1"),
            "people": Value(sheet.cells[row, index].value, f"Data!{column}{row}"),
        }
        for row, place in zip((3, 4, 5), places, strict=True)
        for column, index, year in (("B", 2, 2022), ("C", 3, 2023))
    ]
    discarded = [Discard("Data", cells, "total") for cells in ("A1", "A2:C2", "A6:C6")]
    result = Result([Table("t", rows)], discarded, [*COAST, *EVERYTHING])
    checked = run_checks(make_book(sheet), result)

    assert checked.report.passed
    assert "labels may be wrong" in DOUBTS and DOUBTS in checked.render()


def make_random(source, with_zone):
    """Make zones with their cities, as a report has them, and a table of cities."""
    lines, zones, years = [["Zone", *range(2000, 2004)]], [], range(4)
    for zone in range(source.randint(2, 5)):
        cities = [
            [source.randint(0, 10**6) for _ in years]
            for _ in range(source.randint(1, 6))
        ]
        lines.append([f"Zone {'ABCDE'[zone]}", *map(sum, zip(*cities, strict=True))])
        zones.append((len(lines), len(cities)))
        lines += [[f"  City {'ABCDE'[zone]}{n}", *c] for n, c in enumerate(cities)]
    rows, totals = [], []
    for first, count in zones:
        for column in "BCDE":
            parts = f"Data!{column}{first + 1}:{column}{first + count}"
            totals.append(Total(f"Data!{column}{first}", parts))
            for number in range(first + 1, first + count + 1):
                line = lines[number - 1]
                row = {
                    "city": Value(line[0].strip(), f"Data!A{number}"),
                    "year": Value(2000 + "BCDE".index(column), f"Data!{column}1"),
                    "people": Value(
                        line["ABCDE".index(column)], f"Data!{column}{number}"
                    ),
                }
                if with_zone:
                    row["zone"] = Value(lines[first - 1][0], f"Data!A{first}")
                rows.append(row)
    return make_book(make_sheet(lines)), Result([Table("t", rows)], [], totals)


def test_random_reports():
    source = random.Random(1)
    for _ in range(150):
        assert not check_lost_labels(*make_random(source, True)).warnings
        assert check_lost_labels(*make_random(source, False)).has_doubts


def test_large_ranges_and_many_totals_are_fast():
    """The recipe is not trusted, and a long table can have many groups."""
    count = 20_000
    sheet = make_sheet(
        [[f"Zone {r}" if r % 4 == 1 else f"  City {r}", r] for r in range(1, count + 1)]
    )
    rows = [
        {"city": Value(f"City {r}", f"Data!A{r}"), "people": Value(r, f"Data!B{r}")}
        for r in range(1, count + 1)
        if r % 4 != 1
    ]
    totals = [
        Total(f"Data!B{r}", f"Data!B{r + 1}:B{r + 3}") for r in range(1, count, 4)
    ]
    # Each one has the next one, and the last one has everything.
    totals += [Total(f"Data!C{r}", f"Data!C{r + 1}") for r in range(1, 3000)]
    totals += [Total("Data!C3000", "Data!A1:XFD1048576")]
    for row in range(1, 3001):
        sheet.cells[row, 3] = replace(sheet.cells[row, 2], column=3)

    start = perf_counter()
    report = check_lost_labels(make_book(sheet), Result([Table("t", rows)], [], totals))
    assert perf_counter() - start < 5
    assert report.warnings[_LOST_GROUP].count == count / 4
