import random
from dataclasses import replace
from time import perf_counter

import pytest

from xltidy._shared import is_invisible
from xltidy.book import Cell, CellType, Range, Sheet, Visibility
from xltidy.similar_sheets import (
    Kind,
    compare_sheets,
    find_similar,
    join_ranges,
)

YEARS = range(2021, 2025)
CITIES = ["Lima", "Ica", "Cusco", "Puno", "Tacna", "Piura"]


def make_sheet(name="Data", seed=1, title="Sales", cities=CITIES, years=YEARS):
    """Return a table with a code and a name in each row, and a year in each column."""
    chosen = random.Random(seed)
    sheet = Sheet(name, 1)
    add(sheet, 1, 1, title)
    add(sheet, 2, 1, "(Thousands of dollars)")
    for column, year in enumerate(years, start=3):
        add(sheet, 4, column, year, bold=True)
    for row, city in enumerate(cities, start=5):
        add(sheet, row, 1, 100 + row)
        add(sheet, row, 2, city)
        for column, _ in enumerate(years, start=3):
            add(sheet, row, column, chosen.randint(10_000, 99_999), number_format="0.0")
    add(sheet, 6 + len(cities), 1, "Source: the stores.")
    return sheet


def add(sheet, row, column, value, **marks):
    kind = CellType.TEXT if isinstance(value, str) else CellType.NUMBER
    sheet.cells[row, column] = Cell(row, column, value, kind, **marks)


def change(sheet, row, column, **changes):
    sheet.cells[row, column] = replace(sheet.cells[row, column], **changes)


def describe(changes):
    return [
        (c.kind, ", ".join(c.places), c.cell.value if c.kind is Kind.VALUE else None)
        for c in changes
    ]


def test_only_what_changes():
    changes = compare_sheets(make_sheet(), make_sheet(seed=2, title="Costs"))

    assert describe(changes) == [
        (Kind.VALUE, "A1", "Costs"),
        (Kind.OTHER_FIGURES, "C5:F10", None),
    ]


def test_the_same_sheet_has_no_changes():
    assert compare_sheets(make_sheet(), make_sheet()) == []


def hide_row(sheet):
    sheet.hidden_rows = {6, 7}


def hide_column(sheet):
    sheet.hidden_columns = {3}


def merge(sheet):
    sheet.merged = [Range(1, 1, 1, 4)]


@pytest.mark.parametrize(
    ("edit", "expected"),
    [
        (lambda s: add(s, 2, 1, "(Dollars)"), (Kind.VALUE, "A2", "(Dollars)")),
        (lambda s: change(s, 4, 3, value=2020), (Kind.VALUE, "C4", 2020)),
        (lambda s: add(s, 6, 2, "Junín"), (Kind.VALUE, "B6", "Junín")),
        (lambda s: add(s, 6, 2, "Ica "), (Kind.VALUE, "B6", "Ica ")),
        (lambda s: change(s, 7, 1, value=999), (Kind.VALUE, "A7", 999)),
        (lambda s: add(s, 6, 4, "n.d."), (Kind.VALUE, "D6", "n.d.")),
        (lambda s: add(s, 1, 8, 40), (Kind.VALUE, "H1", 40)),
        (lambda s: s.cells.pop((6, 4)), (Kind.EMPTY, "D6", None)),
        (lambda s: add(s, 6, 4, "  "), (Kind.EMPTY, "D6", None)),
        (
            lambda s: change(s, 6, 4, value=None, type=CellType.NOT_CALCULATED),
            (Kind.VALUE, "D6", None),
        ),
        (lambda s: change(s, 6, 4, number_format="0%"), (Kind.MARKS, "D6", None)),
        (lambda s: change(s, 6, 2, indent=1), (Kind.MARKS, "B6", None)),
        (lambda s: change(s, 6, 2, bold=True), (Kind.MARKS, "B6", None)),
        (
            lambda s: change(s, 6, 2, has_background_color=True),
            (Kind.MARKS, "B6", None),
        ),
        (hide_row, (Kind.HIDDEN, "rows 6:7", None)),
        (hide_column, (Kind.HIDDEN, "column C", None)),
        (merge, (Kind.MERGED, "A1:D1", None)),
    ],
)
def test_a_single_change_is_always_there(edit, expected):
    before, after = make_sheet(), make_sheet()
    edit(after)

    assert expected in describe(compare_sheets(before, after))
    # The other way, there is a change in the same place.
    assert expected[1] in [", ".join(c.places) for c in compare_sheets(after, before)]


def test_a_figure_that_changes_alone_is_there_with_its_value():
    before, after = make_sheet(), make_sheet()
    change(after, 6, 4, value=7)

    assert describe(compare_sheets(before, after)) == [(Kind.VALUE, "D6", 7)]


def test_every_year_changes():
    """All the numbers of the line are different, as in a line of figures."""
    after = make_sheet(seed=2, years=range(2017, 2021))

    changes = describe(compare_sheets(make_sheet(), after))

    years = [
        (Kind.VALUE, place, year)
        for place, year in zip(["C4", "D4", "E4", "F4"], range(2017, 2021), strict=True)
    ]
    assert changes == [*years, (Kind.OTHER_FIGURES, "C5:F10", None)]


def test_equal_texts_with_other_marks_are_not_together():
    before, after = make_sheet(), make_sheet()
    add(after, 6, 3, "...")
    add(after, 7, 3, "...", has_background_color=True)

    values = [c for c in compare_sheets(before, after) if c.kind is Kind.VALUE]

    assert [(c.places, is_invisible(c.cell)) for c in values] == [
        (["C6"], False),
        (["C7"], True),
    ]


def test_a_new_year_and_a_new_city():
    years = range(2021, 2026)
    after = make_sheet(seed=2, years=years, cities=[*CITIES, "Junín"])

    changes = describe(compare_sheets(make_sheet(), after))

    assert (Kind.VALUE, "G4", 2025) in changes
    assert (Kind.VALUE, "B11", "Junín") in changes
    assert (Kind.VALUE, "A11", 111) in changes
    assert (Kind.NEW_FIGURES, "G5:G11, C11:F11", None) in changes


def test_equal_texts_are_together_and_equal_figures_do_not_cut_a_range():
    before, after = make_sheet(), make_sheet(seed=2)
    for row in (5, 6, 7, 9):
        add(after, row, 3, "...", number_format="0.0")
    change(after, 8, 5, value=before.cells[8, 5].value)

    assert describe(compare_sheets(before, after)) == [
        (Kind.VALUE, "C5:C7, C9", "..."),
        (Kind.OTHER_FIGURES, "D5:F10, C8, C10", None),
    ]


def test_everything_that_changes_is_in_a_range():
    """Whoever reads only the changes trusts that the rest is the same."""
    chosen = random.Random(5)
    values = ["", " ", "Ica", "Lima", "n.d.", 0, 1, 2021, 2022, 0.5, 31_415]
    for _ in range(300):
        before, after = make_sheet(), make_sheet(seed=chosen.randint(1, 2))
        for sheet in (before, after):
            for _ in range(chosen.randint(0, 25)):
                place = chosen.randint(1, 13), chosen.randint(1, 8)
                marks = {"bold": chosen.random() < 0.2, "indent": chosen.randint(0, 1)}
                add(sheet, *place, chosen.choice(values), **marks)

        covered = [
            Range.parse(place)
            for change in compare_sheets(before, after)
            for place in change.places
        ]
        for position in before.cells.keys() | after.cells.keys():
            if read(before, position) != read(after, position):
                assert any(position in place for place in covered), position


def read(sheet, position):
    cell = sheet.cells.get(position)
    if cell is None or (isinstance(cell.value, str) and not cell.value.strip()):
        return None
    marks = cell.bold, cell.indent, cell.number_format, is_invisible(cell)
    return cell.type, cell.value, marks


def test_ranges_cover_only_their_cells():
    cells = {(1, 1), (2, 2), (2, 3), (3, 2), (3, 3), (5, 2)}

    assert join_ranges(cells) == ["A1", "B2:C3", "B5"]


def test_sheets_with_the_same_layout():
    sheets = [make_sheet(str(year), year, f"Sales {year}") for year in YEARS]
    other = make_sheet("Staff", cities=["Boss", "Cook", "Guard", "Clerk", "Driver"])
    for row in range(1, 12):
        add(other, row, 9, f"Role {row}")

    similar = find_similar([*sheets, other])

    assert {name: base.name for name, base in similar.items()} == {
        "2022": "2021",
        "2023": "2021",
        "2024": "2021",
    }


def test_a_sheet_is_read_whole_if_it_saves_more_in_the_next_ones():
    """The list of cities changed in 2022, and each later year would repeat it."""
    first = [f"City of the old list {n}" for n in range(20)]
    second = [*first[:10], *(f"City of the new list {n}" for n in range(10))]
    sheets = [make_sheet("2020", 1, cities=first), make_sheet("2021", 2, cities=first)]
    sheets += [make_sheet(str(year), year, cities=second) for year in range(2022, 2040)]

    similar = find_similar(sheets)

    assert similar["2021"].name == "2020"
    assert "2022" not in similar
    assert {similar[str(year)].name for year in range(2023, 2040)} == {"2022"}
    # With only one more, it is shorter to read what changes.
    assert find_similar(sheets[:3])["2022"].name == "2020"


def test_a_visible_sheet_is_not_compared_with_a_hidden_one():
    hidden, visible = make_sheet("Old"), make_sheet("New", seed=2)
    hidden.visibility = Visibility.HIDDEN

    similar = find_similar([hidden, visible])

    assert {name: base.name for name, base in similar.items()} == {"Old": "New"}


def test_empty_sheets_and_charts_are_not_similar():
    sheets = [Sheet("A", 1), Sheet("B", 2), Sheet("Chart", 3, is_chart=True)]

    assert find_similar(sheets) == {}


def test_many_sheets_are_fast():
    cities = [f"City {n}" for n in range(150)]
    sheets = []
    for number in range(150):
        # A tenth of the cities change in each sheet.
        names = [f"{c} {number}" if n % 10 == 0 else c for n, c in enumerate(cities)]
        sheets.append(make_sheet(str(number), number, cities=names))

    start = perf_counter()
    similar = find_similar(sheets)

    assert len(similar) == 149
    assert perf_counter() - start < 5
