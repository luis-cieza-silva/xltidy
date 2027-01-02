import pytest

from driftmend.book import (
    Book,
    BookWarning,
    Cell,
    CellType,
    Range,
    Visibility,
    WarningKind,
)
from driftmend.detect import FileType
from driftmend.inspect_view import find_notes, group_sheets, pick_example

from .sheets import make_sheet

TABLE = [
    ["Imports"],
    ["(Thousands of US$)"],
    ["Region", "Jan", "Feb"],
    ["Lima", 149277471.45, 22974907.25],
    ["Cusco", 5211714.5, 1139146.5],
]


def make_book(*sheets, warnings=()):
    for position, sheet in enumerate(sheets, start=1):
        sheet.position = position
    return Book("report.xlsx", FileType.XLSX, list(sheets), list(warnings))


def scale(sheet, number_format="#,##0.0,"):
    for (row, column), cell in list(sheet.cells.items()):
        if cell.type is CellType.NUMBER:
            sheet.cells[row, column] = Cell(
                row, column, cell.value, cell.type, number_format=number_format
            )
    return sheet


def warn(kind, *names, cells=("B4", "C4", "B5", "C5")):
    kind = WarningKind(kind)
    return [BookWarning(f"about {kind}", name, tuple(cells), kind) for name in names]


def test_numbers_that_excel_divides():
    sheets = [scale(make_sheet(TABLE, name)) for name in ("2023", "2024")]

    [note] = find_notes(
        make_book(*sheets, warnings=warn(WarningKind.SCALED, "2023", "2024"))
    )

    assert note.title == (
        "Some numbers in the file are 1,000 times bigger than what Excel shows"
    )
    assert note.example == (
        'B4 of "2023": Excel shows 149,277.5, and the file has 149,277,471.45'
    )
    assert note.where == "all 2 sheets, B4:C5"
    assert note.to_do == (
        'Check it against the unit in the title: "(Thousands of US$)"'
    )


@pytest.mark.parametrize(
    ("number_format", "value", "shown"),
    [
        ("#,##0,", 2500, "3"),
        ("#,##0.00,,", 1234567, "1.23"),
        ('_-* #,##0.0,_-;-* #,##0.0,_-;_-* "-"_-', 1250, "1.3"),
        ("0.0,%", 1500, None),
        ("#,##0,", -2500, None),
    ],
)
def test_what_excel_shows(number_format, value, shown):
    sheet = scale(make_sheet([[value]]), number_format)

    [note] = find_notes(make_book(sheet, warnings=warn("scaled", "Data", cells=["A1"])))

    assert ("Excel shows" in note.example) == (shown is not None)
    assert shown is None or f"Excel shows {shown}, and" in note.example
    assert f"the file has {value:,}" in note.example


def test_every_kind_of_warning_is_explained():
    explained = set(WarningKind) - {WarningKind.OTHER, WarningKind.HIDDEN}
    for kind in explained:
        book = make_book(make_sheet(TABLE), warnings=warn(kind, "Data", cells=["B4"]))

        [note] = find_notes(book)

        assert "about" not in note.title or kind is WarningKind.EXTENSION
        assert note.is_minor or note.why, kind


def test_empty_texts_are_not_in_the_sheet():
    book = make_book(
        make_sheet(TABLE), warnings=warn("empty text", "Data", cells=["E4", "E5"])
    )

    [note] = find_notes(book)

    assert (note.example, note.where) == ("E4 has an empty text", "E4:E5")


def test_an_unknown_warning_is_never_lost():
    warnings = [BookWarning("Something new.", "Data", ("B4",))]

    [note] = find_notes(make_book(make_sheet(TABLE), warnings=warnings))

    assert (note.title, note.where) == ("Something new", "B4")


def test_what_can_give_wrong_data_goes_first():
    warnings = [
        *warn(WarningKind.SAME_COLOR, "Data"),
        *warn(WarningKind.COVERED, "Data"),
        *warn(WarningKind.SCALED, "Data"),
    ]
    book = make_book(scale(make_sheet(TABLE)), warnings=warnings)

    titles = [note.title for note in find_notes(book)]

    assert [title.split()[1] for title in titles] == ["numbers", "content", "content"]
    assert "background" in titles[-1]


@pytest.mark.parametrize(
    ("cells", "where"),
    [
        (["D10", "E10", "D11", "E11"], "D10:E11"),
        (["A1", "C1", "A2"], "A1:A2 and C1"),
        (["A1", "A3", "A5", "A7", "A9"], "A1, A3, A5 and 2 more"),
    ],
)
def test_cells_are_joined(cells, where):
    rows = [["x"] * 5 for _ in range(12)]
    book = make_book(make_sheet(rows), warnings=warn("covered", "Data", cells=cells))

    assert find_notes(book)[0].where == where


def test_where_with_several_sheets():
    sheets = [make_sheet(TABLE, name) for name in "ABCDE"]

    def where(*warnings):
        return find_notes(make_book(*sheets, warnings=warnings))[0].where

    assert where(*warn("covered", "B")) == 'sheet "B", B4:C5'
    assert where(*warn("covered", "A", "B")) == '2 of 5 sheets ("A" and "B"), B4:C5'
    different = [*warn("covered", "A"), *warn("covered", "B", "C", "D", cells=["A1"])]
    assert where(*different) == '4 of 5 sheets: "A" B4:C5; "B" A1; "C" A1; and 1 more'


def test_only_the_notes_of_one_sheet():
    sheets = [make_sheet(TABLE, name) for name in "AB"]
    book = make_book(*sheets, warnings=warn("covered", "A", "B"))

    [note] = find_notes(book, sheets[1])

    assert (note.where, note.example) == ("B4:C5", "B4 has 149,277,471.45")


def test_hidden_content():
    part = make_sheet(TABLE, hidden_columns={2})
    secret = make_sheet([["draft"]], "Secret", visibility=Visibility.HIDDEN)

    [note] = find_notes(make_book(part))
    assert note.title == "Part of the table is hidden in Excel"
    assert note.where == "column B"
    assert note.example == "B4 has 149,277,471.45, and you do not see it"

    [note] = find_notes(make_book(make_sheet(TABLE), secret))
    assert note.title == "There are hidden sheets in Excel"
    assert note.where == 'sheet "Secret", the whole sheet'


def test_columns_that_are_not_printed():
    going_on = make_sheet(TABLE, print_areas=[Range.parse("A1:B5")])
    [note] = find_notes(make_book(going_on))
    assert "may go on outside" in note.title
    assert note.where == "column C"
    assert not note.is_minor

    apart = make_sheet([*TABLE, ["note"]], print_areas=[Range.parse("A1:C5")])
    [note] = find_notes(make_book(apart))
    assert note.where == "1 cell from A6"
    assert note.is_minor


def test_sheets_with_the_same_layout_are_together():
    other = make_sheet([[f"other {n}"] for n in range(20)], "Notes")
    sheets = [make_sheet(TABLE, str(year)) for year in range(2020, 2024)]
    hidden = make_sheet(TABLE, "Old", visibility=Visibility.HIDDEN)

    groups = group_sheets(make_book(other, *sheets, hidden))

    labels = [(group.label, len(group.sheets)) for group in groups]
    assert labels == [("Notes", 1), ("2020 to 2023", 4), ("Old", 1)]


def test_the_example_has_data_and_its_titles():
    cover = make_sheet([["Cover"], ["2024"]], "Cover")
    book = make_book(cover, make_sheet(TABLE, "A"), make_sheet(TABLE, "B"))

    sheet, cells = pick_example(book, find_notes(book))
    assert sheet.name == "A"
    assert [cell.value for cell in cells][:2] == ["Imports", "(Thousands of US$)"]
    assert cells[-1].coordinate == "C5"

    book.warnings = warn(WarningKind.COVERED, "B")
    assert pick_example(book, find_notes(book))[0].name == "B"


def test_the_example_leaves_out_what_is_far_from_the_table():
    rows = [[*row, *[None] * (5 - len(row)), "check", 9] for row in TABLE]
    sheet = make_sheet(rows, print_areas=[Range.parse("A1:C5")])

    cells = pick_example(make_book(sheet), [])[1]

    assert {cell.column for cell in cells} <= {1, 2, 3}


def test_the_example_without_figures():
    assert pick_example(make_book(make_sheet([])), []) is None
    [cell] = pick_example(make_book(make_sheet([["only text"]])), [])[1]
    assert cell.value == "only text"
