import json
from datetime import datetime, time, timedelta

import pytest

from xltidy.book import (
    Book,
    BookWarning,
    Cell,
    CellType,
    Range,
    Sheet,
    Visibility,
)
from xltidy.detect import FileType
from xltidy.inspection import (
    RequestError,
    list_sheets,
    render,
    show_cells,
    summarize,
)


def make_sheet(name="Data", rows=3, columns=3, position=1, text="value"):
    cells = {
        (row, column): Cell(row, column, f"{text} {row}-{column}", CellType.TEXT)
        for row in range(1, rows + 1)
        for column in range(1, columns + 1)
    }
    return Sheet(name, position, cells=cells)


def make_book(*sheets, warnings=()):
    return Book("report.xlsx", FileType.XLSX, list(sheets), list(warnings))


def make_cells(*cells):
    return make_book(Sheet("Data", 1, cells={(c.row, c.column): c for c in cells}))


@pytest.mark.parametrize(
    ("sheets", "rows", "columns", "text"),
    [(1, 5000, 50, "v" * 500), (22, 130, 18, "value"), (300, 20, 5, "value")],
)
def test_summary_has_a_size_limit_and_names_every_sheet(sheets, rows, columns, text):
    book = make_book(
        *(
            make_sheet(f"Sheet {n}", rows, columns, n, text)
            for n in range(1, sheets + 1)
        )
    )

    summary = summarize(book)
    output = render(summary)

    assert len(output) < 13_000
    assert [sheet["name"] for sheet in summary["sheets"]] == [
        sheet.name for sheet in book.sheets
    ]
    assert all(f'"Sheet {n}"' in output for n in range(1, sheets + 1))
    assert "Use --sheet" in output


def test_summary_gives_more_detail_about_the_first_sheets():
    book = make_book(*(make_sheet(f"S{n}", 130, 8, n) for n in range(1, 23)))

    rows = [s["sample"]["rows_shown"] for s in summarize(book)["sheets"]]

    assert rows[0] == 13
    assert rows[-1] < rows[0]


def test_sample_has_the_first_and_last_rows_and_says_what_is_missing():
    book = make_book(make_sheet(rows=100, columns=12))

    summary = summarize(book)

    sample = summary["sheets"][0]["sample"]
    cells = {cell["cell"] for cell in sample["cells"]}
    assert {"A1", "A10", "A98", "A100"} <= cells
    assert not {"A11", "A97", "I1"} & cells
    assert sample["cells_left_out"]["1"] == 4
    output = render(summary)
    assert "13 of 100 visible rows" in output
    assert "+4 cells" in output


def test_sample_shortens_long_texts_and_says_so():
    book = make_cells(Cell(1, 1, "x" * 130, CellType.TEXT))

    assert f'A1 "{"x" * 100}" [+30 characters]' in render(summarize(book))
    # The detail has the full text.
    assert f'A1 "{"x" * 130}"' in render(show_cells(book, None, None))


def test_sample_skips_rows_with_only_spaces():
    sheet = make_sheet()
    last = max(row for row, _ in sheet.cells)
    before = summarize(make_book(sheet))["sheets"][0]["sample"]
    sheet.cells[last + 5, 1] = Cell(last + 5, 1, "  ", CellType.TEXT)

    assert summarize(make_book(sheet))["sheets"][0]["sample"] == before


def test_sample_skips_hidden_cells_and_detail_marks_them():
    sheet = make_sheet()
    sheet.hidden_rows = {2}
    sheet.hidden_columns = {3}
    book = make_book(sheet)

    summary = summarize(book)
    detail = show_cells(book, None, None)

    assert [c["cell"] for c in summary["sheets"][0]["sample"]["cells"]] == [
        *("A1", "B1", "A3", "B3")
    ]
    assert "Hidden rows: 2" in render(summary)
    assert "Hidden columns: C" in render(summary)
    assert {c["cell"] for c in detail["cells"] if c.get("hidden")} == {
        *("C1", "A2", "B2", "C2", "C3")
    }
    assert 'A2 "value 2-1" [hidden]' in render(detail)


def test_equal_warnings_are_shown_once_with_their_sheets():
    warnings = [
        BookWarning("Divided.", "2005", tuple(f"A{n}" for n in range(1, 9))),
        BookWarning("Divided.", "2006", ("B1",)),
        BookWarning("Other.", "2006"),
        BookWarning("About the file."),
    ]
    book = make_book(make_sheet("2005"), make_sheet("2006"), warnings=warnings)

    output = render(summarize(book))

    assert output.count("Divided.") == 1
    assert "9 cells: A1, A2, A3, A4, A5 and 4 more" in output
    assert "Sheets: 2005, 2006" in output
    # The detail has only the warnings of its sheet, and those of the file.
    detail = render(show_cells(book, "2005", None))
    assert "8 cells" in detail
    assert "About the file." in detail
    assert "Other." not in detail


def test_every_kind_of_value():
    book = make_cells(
        Cell(1, 1, "two\nlines", CellType.TEXT, bold=True, indent=2),
        Cell(1, 2, 0.1, CellType.NUMBER, number_format="0%"),
        Cell(1, 3, True, CellType.BOOLEAN),
        Cell(1, 4, "#N/A", CellType.ERROR),
        Cell(1, 5, None, CellType.NOT_CALCULATED),
        Cell(1, 6, datetime(2026, 1, 31), CellType.DATE),
        Cell(1, 7, time(8, 15), CellType.DATE),
        Cell(1, 8, timedelta(hours=30, minutes=5), CellType.DATE),
    )

    data = show_cells(book, None, None)
    output = render(data)

    assert 'A1 "two\\nlines" [bold, indent 2] | B1 0.1 [f1] | C1 True' in output
    assert "D1 #N/A | E1 not calculated | F1 2026-01-31T00:00:00" in output
    assert "G1 08:15:00 | H1 30:05:00" in output
    assert "f1: 0%" in output
    assert json.loads(json.dumps(data)) == data


def test_detail_stops_at_the_limit_and_says_how_to_continue():
    book = make_book(make_sheet(rows=10))

    first = show_cells(book, None, None, limit=7)

    # Two full rows, because the third does not fit.
    assert [cell["cell"] for cell in first["cells"]][-1] == "C2"
    assert first["omitted"] == (
        "Showing 6 of 30 cells. Use --range A3:C10 to see the rest, "
        "or --limit 30 to see all."
    )
    rest = show_cells(book, None, "A3:C10", limit=30)
    assert rest["cells"][0]["cell"] == "A3"
    assert "omitted" not in rest


def test_detail_of_a_row_longer_than_the_limit():
    data = show_cells(make_book(make_sheet(rows=1, columns=9)), None, None, limit=4)

    assert len(data["cells"]) == 4
    assert data["omitted"] == "Showing 4 of 9 cells. Use --limit 9 to see all."


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("B2:C3", "B2:C3"),
        ("b2", "B2:B2"),
        ("B:C", "B1:C3"),
        ("2:3", "A2:C3"),
        ("X50:Z60", "X50:Z60"),
    ],
)
def test_ranges(text, expected):
    data = show_cells(make_book(make_sheet()), None, text)

    assert data["range"] == expected


def test_range_without_cells():
    output = render(show_cells(make_book(make_sheet()), None, "X50:Z60"))

    assert "No cells in X50:Z60." in output


@pytest.mark.parametrize("text", ["", "A1:", "1A", "hello world", "C3:A1"])
def test_invalid_ranges(text):
    with pytest.raises(RequestError, match="not a valid range"):
        show_cells(make_book(make_sheet()), None, text)


def test_unknown_or_missing_sheet_lists_the_available_ones():
    book = make_book(make_sheet("2005"), make_sheet("2006"))

    with pytest.raises(RequestError, match="'2005', '2006'"):
        show_cells(book, "2007", None)
    with pytest.raises(RequestError, match="'2005', '2006'"):
        show_cells(book, None, "A1")


def test_special_sheets():
    hidden = make_sheet("Secret")
    hidden.visibility = Visibility.VERY_HIDDEN
    hidden.merged = [Range(1, 1, 1, 3)]
    book = make_book(hidden, Sheet("Chart", 2, is_chart=True), Sheet("Empty", 3))

    output = render(summarize(book))

    assert '"Secret" (very hidden), A1:C3, 9 cells with content' in output
    assert "Merged: A1:C1" in output
    assert '"Chart", a chart without cells' in output
    assert '"Empty", empty' in output
    assert "No cells." in render(show_cells(book, "Empty", None))


@pytest.mark.parametrize(
    ("wanted", "expected"),
    [
        ("1", "First"),
        ("3", "Last"),
        ("-1", "Last"),
        ("-3", "First"),
        ("sheet2", "Middle"),
        ("SHEET-1", "Last"),
        ("Middle", "Middle"),
        ("middle", "Middle"),
    ],
)
def test_sheet_by_name_or_position(wanted, expected):
    names = ("First", "Middle", "Last")
    book = make_book(*(make_sheet(n, position=i) for i, n in enumerate(names, 1)))

    data = show_cells(book, wanted, None)

    assert data["sheets"][0]["name"] == expected
    assert data["warnings"] == []


@pytest.mark.parametrize("wanted", ["0", "4", "-4", "sheet4", "sheet0"])
def test_position_that_does_not_exist(wanted):
    book = make_book(*(make_sheet(n) for n in "ABC"))

    with pytest.raises(RequestError, match="The file has 3"):
        show_cells(book, wanted, None)


def test_a_name_that_looks_like_a_position_wins():
    book = make_book(make_sheet("2"), make_sheet("Sheet1"), make_sheet("2005"))

    by_number = show_cells(book, "2", None)
    by_word = show_cells(book, "sheet1", None)
    year = show_cells(book, "2005", None)

    assert by_number["sheets"][0]["name"] == "2"
    assert "in that position is 'Sheet1'" in by_number["warnings"][0]["message"]
    assert by_word["sheets"][0]["name"] == "Sheet1"
    assert "in that position is '2'" in by_word["warnings"][0]["message"]
    # There is no position 2005, so there is nothing to warn about.
    assert year["sheets"][0]["name"] == "2005"
    assert year["warnings"] == []


def test_list_sheets():
    hidden = make_sheet("Secret", position=2)
    hidden.visibility = Visibility.HIDDEN
    book = make_book(
        make_sheet("Data"),
        hidden,
        Sheet("Chart", 3, is_chart=True),
        Sheet("Empty", 4),
    )

    data = list_sheets(book)

    assert data["count"] == 4
    assert render(data).splitlines() == [
        "report.xlsx (.xlsx), 4 sheets",
        '  1: "Data", A1:C3, 9 cells',
        '  2: "Secret", A1:C3, 9 cells, hidden',
        '  3: "Chart", chart',
        '  4: "Empty", empty',
    ]
