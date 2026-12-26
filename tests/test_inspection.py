import json
from dataclasses import replace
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
    show_differences,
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
    book = make_book(
        *(make_sheet(f"S{n}", 130, 8, n, text=f"text {n}") for n in range(1, 23))
    )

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
    assert '| C2 "value 2-3" | [hidden] in A2:C2' in render(detail)
    assert 'C3 "value 3-3" [hidden]' in render(detail)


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


def make_years(count, rows=20, changed=0):
    """Return a sheet for each year, with the same labels except for some."""
    sheets = []
    for year in range(2001, 2001 + count):
        sheet = make_sheet(str(year), rows, 1, year - 2000)
        add(sheet, 1, 1, f"Sales of {year}")
        for row in range(3, rows + 1):
            sheet.cells[row, 2] = Cell(row, 2, year * row + 0.5, CellType.NUMBER)
            if row < 3 + changed:
                add(sheet, row, 1, f"Store {row} of {year}")
        sheets.append(sheet)
    return make_book(*sheets)


def add(sheet, row, column, text):
    sheet.cells[row, column] = Cell(row, column, text, CellType.TEXT)


def test_summary_shows_only_what_changes_in_a_similar_sheet():
    book = make_years(3)
    add(book.sheets[2], 2, 1, "(Dollars)")

    summary = summarize(book)
    first, second, third = render(summary).split("Sheet ")[1:]

    assert "2 more sheets have this layout. Read whole only this one" in first
    assert "Sample: 13 of 20 visible rows" in first
    assert second.splitlines()[1:] == [
        '  Same layout as "2001". Everything that changes:',
        '    A1 "Sales of 2002"',
        "    Other figures: B3:B20",
        "",
    ]
    assert 'A1 "Sales of 2003"\n    A2 "(Dollars)"\n' in third
    assert json.loads(json.dumps(summary)) == summary
    assert summary["sheets"][1]["changes"]["left_out"] == 0


def test_a_similar_sheet_with_the_same_content():
    book = make_book(make_sheet("A"), make_sheet("B"))

    assert 'Same layout and content as "A".' in render(summarize(book))


def test_summary_says_how_many_changes_are_left_out():
    """With many sheets, nobody must think that the summary has everything."""
    book = make_years(20, rows=400, changed=60)

    output = render(summarize(book))

    assert len(output) <= 12_000
    for sheet in output.split("\nSheet ")[2:]:
        year = sheet.split('"')[1]
        assert "Everything that changes" not in sheet
        assert "changes" in sheet
        assert f'Use --differences --sheet "{year}" to see' in sheet


def test_the_space_left_is_first_for_the_changes_and_then_for_the_samples():
    book = make_years(29, rows=300, changed=12)

    sheets = summarize(book)["sheets"]

    assert sheets[0]["sample"]["rows_shown"] < 13
    assert sheets[1]["changes"]["left_out"] == 0
    # There is no space for more, and the last ones say it.
    assert sheets[-1]["changes"]["left_out"] > 0


def test_a_part_of_the_changes_says_how_many_are_left_out():
    book = make_years(25, rows=400, changed=30)

    data = summarize(book)
    lines = render(data).splitlines()

    changes = data["sheets"][-1]["changes"]
    assert changes["shown"] and changes["left_out"]
    assert lines.count('  Same layout as "2001". Part of what changes:') > 0
    assert lines[-1] == (
        f"    {changes['left_out']} changes more. Use --differences --sheet "
        '"2025" to see everything.'
    )


def test_changes_in_many_places_do_not_look_complete():
    book = make_years(12, rows=400, changed=8)
    for sheet in book.sheets[1:]:
        # The same mark in many cells that are not together.
        for row in range(20, 400, 4):
            add(sheet, row, 2, "n.d.")

    data = summarize(book)
    last = render(data).split("\nSheet ")[-1]

    assert data["sheets"][-1]["changes"]["left_out"] == 0
    assert "Part of what changes" in last and "85 more" in last
    assert 'Use --differences --sheet "2012" to see everything.' in last


def test_a_long_text_that_changes_is_whole_or_says_that_it_is_not():
    book = make_years(2, rows=100)
    note = "Note. " * 50 + "Estimated figures."
    add(book.sheets[1], 2, 1, note)

    assert f'A2 "{note}"' in render(summarize(book))
    # There is no space for it here.
    big = make_years(60, rows=100)
    for sheet in big.sheets[1:]:
        add(sheet, 2, 1, f"{note} {sheet.name}")
    last = render(summarize(big)).split("\nSheet ")[-1]
    assert "Everything that changes" not in last


def test_differences_of_one_sheet_have_no_limits():
    book = make_years(20, rows=400, changed=60)

    data = show_differences(book, "2015")

    assert [sheet["name"] for sheet in data["sheets"]] == ["2015"]
    output = render(data)
    assert "report.xlsx (.xlsx), only what changes" in output
    assert "Everything that changes:" in output
    assert all(f'"Store {row} of 2015"' in output for row in range(3, 63))


def test_differences_of_one_sheet_have_a_size_limit_too():
    """An agent whose tool cuts the end would believe that it has everything."""
    book = make_years(3, rows=2000, changed=450)

    output = render(show_differences(book, "2002"))

    assert 11_000 < len(output) <= 12_000
    assert "Everything that changes" not in output
    assert "Other figures: B3:B2000" in output
    shown = [row for row in range(3, 453) if f'"Store {row} of 2002"' in output]
    assert shown == list(range(3, len(shown) + 3)) and len(shown) < 450
    assert output.endswith(
        f'    {450 - len(shown)} changes more. Use --sheet "2002" --range '
        f"A{len(shown) + 3}:B2000 to see everything."
    )
    # Every other sheet has a command of its own.
    every = render(show_differences(book))
    assert "Showing 1 of 2 sheets" in every and '"2003"' in every


@pytest.mark.parametrize("changed", [0, 1000])
def test_differences_in_too_many_places_have_a_size_limit(changed):
    book = make_years(2, rows=8000, changed=changed)
    for row in range(3, 8000, 2):
        cell = book.sheets[1].cells[row, 2]
        book.sheets[1].cells[row, 2] = replace(cell, number_format="0.0")

    output = render(show_differences(book, "2002"))

    assert len(output) <= 12_000
    assert "[f1] in B3, B5, B7" in output and "3,989 more" in output
    assert "Part of what changes" in output
    # From the first row, because some of the places that are left out are above.
    assert 'Use --sheet "2002" --range A1:B8000 to see everything.' in output


def test_a_change_that_is_longer_than_the_limit():
    book = make_years(2, rows=4000)
    add(book.sheets[1], 2, 1, "x" * 15_000)

    output = render(show_differences(book))

    assert "Part of what changes" in output
    assert "Other figures: B3:B4000" in output
    assert "--range A2:B4000 to see everything." in output


def test_differences_of_every_sheet_say_which_ones_do_not_fit():
    book = make_years(20, rows=400, changed=60)

    data = show_differences(book)

    shown = [sheet["name"] for sheet in data["sheets"]]
    left_out = [str(year) for year in range(2002, 2021) if str(year) not in shown]
    assert shown and left_out and len(render(data)) < 13_000
    assert data["omitted"].startswith(f"Showing {len(shown)} of 19 sheets. ")
    assert data["omitted"].endswith(
        "others: " + ", ".join(f'"{year}"' for year in left_out) + "."
    )
    assert "omitted" not in show_differences(make_years(3))


def test_differences_of_a_sheet_that_is_not_compared():
    with pytest.raises(RequestError, match="'2001' is not compared"):
        show_differences(make_years(3), "1")
    with pytest.raises(RequestError, match="No sheet has the same layout"):
        show_differences(make_book(make_sheet()))


def test_detail_has_a_size_limit_and_ends_with_a_whole_row():
    """Many agents cut a long output, and then the end of a sheet is lost."""
    book = make_book(make_sheet(rows=200, columns=4, text="a long value " * 4))

    first = show_cells(book, None, None)

    output = render(first)
    assert 10_000 < len(output) <= 12_000
    last = first["cells"][-1]["cell"]
    assert last.startswith("D")
    assert f"Use --range A{int(last[1:]) + 1}:D200 to see the rest" in output
    # Whoever asks for more cells gets them.
    assert len(show_cells(book, None, None, limit=800)["cells"]) == 800


def test_detail_of_a_row_longer_than_the_size_limit():
    book = make_book(make_sheet(rows=2, columns=30, text="x" * 1000))

    assert len(show_cells(book, None, None)["cells"]) == 30


def make_row(*values, row=1, **marks):
    """Return a row of cells from the column A. None leaves its cell empty."""
    kinds = {str: CellType.TEXT, datetime: CellType.DATE}
    return [
        Cell(row, column, value, kinds.get(type(value), CellType.NUMBER), **marks)
        for column, value in enumerate(values, start=1)
        if value is not None
    ]


def read_rows(book, **options):
    """Return the lines of the cells, without the note about the numbers."""
    output = render(show_cells(book, None, None, short_numbers=True, **options))
    lines = output.split("\nCells in ")[1].splitlines()[1:]
    return [line.strip() for line in lines if not line.startswith("  (Long runs")]


def test_a_long_run_of_numbers_shows_the_first_and_the_last():
    book = make_cells(*make_row("North", 10.5, 11, 12, 13.25))

    assert read_rows(book) == [
        'A1 "North" | B1 10.5 | ... 2 more numbers ... | E1 13.25'
    ]
    output = render(show_cells(book, None, None, short_numbers=True))
    assert "To see them, add --all-numbers" in output
    # Only the text for agents is shorter: programs and people get every number.
    whole = show_cells(book, None, None)
    assert "left_out" not in json.dumps(whole)
    assert "C1 11 | D1 12" in render(whole)
    assert "--all-numbers" not in render(whole)


def test_a_short_run_of_numbers_is_whole():
    book = make_cells(*make_row("North", 10.5, 11, 12))

    assert read_rows(book) == ['A1 "North" | B1 10.5 | C1 11 | D1 12']
    output = render(show_cells(book, None, None, short_numbers=True))
    assert "--all-numbers" not in output


@pytest.mark.parametrize("middle", ["n.d.", None, 2024, datetime(2024, 1, 31)], ids=str)
def test_what_is_not_a_figure_is_never_left_out(middle):
    """A text, an empty cell or a period says something about the table."""
    [line] = read_rows(make_cells(*make_row(1, 2, 3, middle, 5, 6, 7)))

    assert "more numbers" not in line
    assert ("D1" in line) == (middle is not None)


def test_a_row_of_texts_is_whole():
    book = make_cells(*make_row("Store", "Units", "Sales", "Cost", "Margin", "Tax"))

    [line] = read_rows(book)

    assert line.count(" | ") == 5 and "more numbers" not in line


@pytest.mark.parametrize("marks", [{"bold": True}, {"number_format": "0%"}])
def test_a_number_with_other_marks_is_never_left_out(marks):
    cells = make_row(1, 2, 3, 4, 5, 6, 7, 8, 9)
    cells[4] = replace(cells[4], **marks)

    [line] = read_rows(make_cells(*cells))

    assert "A1 1 | ... 2 more numbers ... | D1 4 | E1 5 [" in line
    assert "] | F1 6 | ... 2 more numbers ... | I1 9" in line


def test_a_run_with_marks_says_where_they_are():
    [line] = read_rows(make_cells(*make_row(1, 2, 3, 4, bold=True)))

    assert line == "A1 1 | ... 2 more numbers ... | D1 4 | [bold] in A1:D1"


def test_a_hidden_column_ends_a_run_of_numbers():
    sheet = Sheet("Data", 1, hidden_columns={5})
    sheet.cells = {(1, c.column): c for c in make_row(*range(1, 10))}

    [line] = read_rows(make_book(sheet))

    assert "D1 4 | E1 5 [hidden] | F1 6" in line


def test_a_run_of_numbers_ends_with_its_row():
    cells = [*make_row(1, 2, 3), *make_row(None, None, None, 4, 5, 6, row=2)]

    assert read_rows(make_cells(*cells)) == [
        "A1 1 | B1 2 | C1 3",
        "D2 4 | E2 5 | F2 6",
    ]


def test_numbers_that_are_left_out_do_not_use_the_limit_of_cells():
    rows = [c for n in range(1, 21) for c in make_row(*range(1, 201), row=n)]
    book = make_cells(*rows)

    assert len(read_rows(book)) == 20
    # Without them, the size of the text is still the limit.
    longer = [c for n in range(1, 901) for c in make_row(*range(1, 11), row=n)]
    output = render(show_cells(make_cells(*longer), None, None, short_numbers=True))
    assert 10_000 < len(output) <= 12_000
    assert "to see the rest" in output
    # With every number, the limit of cells is there even if the text is short.
    small = [c for n in range(1, 51) for c in make_row(*range(1, 23), row=n)]
    assert len(show_cells(make_cells(*small), None, None)["cells"]) == 45 * 22
    # An explicit limit counts every cell.
    data = show_cells(book, None, None, limit=400, short_numbers=True)
    assert len(data["cells"]) == 400


def test_marks_of_many_cells_are_written_once():
    cells = [Cell(1, 1, "Lima", CellType.TEXT, bold=True)]
    formats = ["0.0", "0.0", "0.0", "0.0", "0%", "0%"]
    for column, number_format in enumerate(formats, start=2):
        cells.append(
            Cell(1, column, column, CellType.NUMBER, number_format=number_format)
        )
    # Nothing says what is in column H, so no range can cover it.
    cells.append(Cell(1, 9, 9, CellType.NUMBER, number_format="0%"))

    assert render(show_cells(make_cells(*cells), None, None)).endswith(
        'A1 "Lima" [bold] | B1 2 | C1 3 | D1 4 | E1 5 | F1 6 [f2] | G1 7 [f2] | '
        "I1 9 [f2] | [f1] in B1:E1"
    )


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
        '  2: "Secret", A1:C3, 9 cells, hidden, same layout as "Data"',
        '  3: "Chart", chart',
        '  4: "Empty", empty',
    ]
