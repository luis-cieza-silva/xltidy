import json
from pathlib import Path

import pytest
from openpyxl import Workbook
from typer.testing import CliRunner

from xltidy._dates import find_latest_year_month, hide_periods
from xltidy._units import find_unit_phrase
from xltidy.cli import app
from xltidy.compare import compare_files, find_files
from xltidy.compare_view import as_data, render
from xltidy.form import describe
from xltidy.read import read_book

BANKS = ["North", "South", "East"]


def save(path, rows, *, sheet="Data", merged=(), more=None, start=(1, 1)):
    """Save the rows as they are. `more` has other sheets: name and rows."""
    workbook = Workbook()
    workbook.active.title = sheet
    for name, content in {sheet: rows, **(more or {})}.items():
        page = workbook[name] if name in workbook else workbook.create_sheet(name)
        for number, row in enumerate(content, start=start[0]):
            for column, value in enumerate(row, start=start[1]):
                page.cell(number, column, value)
    for block in merged:
        workbook[sheet].merge_cells(block)
    workbook.save(path)
    return path


def make_banks(banks, year=2023, unit="soles", seed=1):
    """Return a table with two columns for each bank, under its name."""
    top, below = [None], ["Account"]
    for bank in banks:
        top += [bank, None]
        below += ["Local", "Foreign"]
    figures = [
        [name, *(seed * 100 + n * k for k in range(1, len(banks) * 2 + 1))]
        for n, name in enumerate(["Cash", "Loans", "Deposits"], start=1)
    ]
    return [[f"Balance of {year}"], [f"(Thousands of {unit})"], top, below, *figures]


def make_table(header, rows=4, seed=1):
    names = ["Lima", "Cusco", "Puno", "Tacna", "Ica", "Piura"]
    figures = [
        [names[n], *(seed * 10 + n * k for k in range(1, len(header)))]
        for n in range(rows)
    ]
    return [header, *figures]


def compare_tables(folder, before, after):
    files = [save(folder / "r-2023.xlsx", before), save(folder / "r-2024.xlsx", after)]
    comparison = compare_files(files)
    [change] = comparison.changes
    return comparison, change


def list_letters(columns):
    return [column.letter for column in columns]


# What is not a change


def test_other_figures_dates_and_rows_are_not_a_change(tmp_path):
    before = make_banks(BANKS, 2023)
    after = make_banks(BANKS, 2024, seed=7)
    after += [["Bonds", 1, 2, 3, 4, 5, 6], ["Note: made up."]]

    comparison, change = compare_tables(tmp_path, before, after)

    assert not change.is_change
    assert not comparison.has_changes
    assert len(comparison.groups) == 1
    assert "all have the same form" in render(comparison)


def test_a_window_of_years_that_goes_on_is_not_a_change(tmp_path):
    before = make_table(["City", 2020, 2021, 2022])
    after = make_table(["City", 2021, 2022, 2023])

    _, change = compare_tables(tmp_path, before, after)

    assert not change.is_change


def test_how_the_lines_of_a_header_are_divided_is_not_a_change(tmp_path):
    before = [["City", "Number", "Total"], [None, "of homes", "sales"]]
    before += [["Lima", 1, 2], ["Cusco", 3, 4]]
    after = [[None], ["City", "Number of homes", "Total sales"]]
    after += [["Lima", 1, 2], ["Cusco", 3, 4]]

    _, change = compare_tables(tmp_path, before, after)
    [sheet] = change.sheets

    assert not sheet.moves_columns
    assert not sheet.renamed and not sheet.restyled


# What is a change


def test_a_new_group_moves_the_next_ones(tmp_path):
    before = make_banks(BANKS)
    after = make_banks(["North", "Central", "South", "East"])

    comparison, change = compare_tables(tmp_path, before, after)
    [sheet] = change.sheets
    text = render(comparison)

    assert list_letters(sheet.new) == ["D", "E"]
    assert {pair.offset for pair in sheet.moved} == {2}
    assert not sheet.renamed and not sheet.gone
    assert 'D:E  "Central": Local, Foreign' in text
    assert "D:G is now F:I, 2 columns to the right" in text
    assert 'D:E was "South", and now it is "Central"' in text


def test_a_group_that_is_gone(tmp_path):
    _, change = compare_tables(
        tmp_path, make_banks(BANKS), make_banks(["North", "East"])
    )
    [sheet] = change.sheets

    assert list_letters(sheet.gone) == ["D", "E"]
    assert {pair.offset for pair in sheet.moved} == {-2}


def test_a_group_with_another_name_in_the_same_place(tmp_path):
    comparison, change = compare_tables(
        tmp_path, make_banks(BANKS), make_banks(["North", "Pacific", "East"])
    )
    [sheet] = change.sheets

    assert not sheet.moves_columns
    assert len(sheet.renamed) == 2
    assert 'D:E  "South" is now "Pacific"' in render(comparison)


def test_the_whole_table_moves(tmp_path):
    table = make_banks(BANKS)
    files = [
        save(tmp_path / "2023.xlsx", table),
        save(tmp_path / "2024.xlsx", table, start=(1, 2)),
        save(tmp_path / "2025.xlsx", table),
    ]

    comparison = compare_files(files)
    groups = [[file.name for file in group] for group in comparison.groups]

    assert [change.sheets[0].whole_move for change in comparison.changes] == [1, -1]
    assert groups == [["2023.xlsx", "2025.xlsx"], ["2024.xlsx"]]
    assert "The whole table moved 1 column to the right" in render(comparison)


def test_two_columns_in_the_place_of_each_other(tmp_path):
    before = make_table(["City", "Sales", "Costs", "Taxes", "Profit"])
    after = make_table(["City", "Profit", "Costs", "Taxes", "Sales"])

    _, change = compare_tables(tmp_path, before, after)
    [sheet] = change.sheets

    moves = {p.after.name: (p.before.letter, p.after.letter) for p in sheet.moved}
    assert moves == {"Sales": ("B", "E"), "Profit": ("E", "B")}
    assert not sheet.renamed and not sheet.new and not sheet.gone


@pytest.mark.parametrize(
    ("after", "new", "moved"),
    [
        (["City", 2020, 2021, 2022, 2023], ["B"], 3),
        (["City", 2021, 2022, 2023, 2024], ["E"], 0),
        (["City", 2023, 2022, 2021], [], 2),
    ],
)
def test_the_years_say_which_column_is_new(tmp_path, after, new, moved):
    before = make_table(["City", 2021, 2022, 2023])

    comparison, change = compare_tables(tmp_path, before, make_table(after))
    [sheet] = change.sheets

    assert list_letters(sheet.new) == new
    assert len(sheet.moved) == moved
    # The groups and the changes say the same.
    assert (len(comparison.groups) == 2) == sheet.moves_columns


def test_only_the_capital_letters_change(tmp_path):
    comparison, change = compare_tables(
        tmp_path,
        make_table(["City", "Monto", "Tasa (1)"]),
        make_table(["City", "MONTO", "Tasa (2)"]),
    )
    [sheet] = change.sheets

    assert not sheet.moves_columns and not sheet.renamed
    assert [pair.after.name for pair in sheet.restyled] == ["MONTO", "Tasa (2)"]
    assert '"Monto" is now "MONTO"' in render(comparison)
    # A script that looks for the letter still reads the same.
    assert len(comparison.groups) == 1


def test_the_unit_the_sheet_and_the_first_row(tmp_path):
    files = [
        save(tmp_path / "2023.xlsx", make_banks(BANKS, unit="new soles"), sheet="P1"),
        save(tmp_path / "2024.xlsx", [[None], *make_banks(BANKS)], sheet="7"),
    ]

    comparison = compare_files(files)
    text = render(comparison)

    assert not comparison.changes[0].moves_columns
    assert 'The sheet was called "P1"' in text
    assert 'The unit is "Thousands of soles"; before, "Thousands of new soles"' in text
    assert "The data starts in row 6; before, in row 5" in text


def test_another_scale_is_another_form(tmp_path):
    after = make_banks(BANKS)
    after[1] = ["(Millions of soles)"]

    comparison, change = compare_tables(tmp_path, make_banks(BANKS), after)

    assert change.sheets[0].has_other_unit
    assert len(comparison.groups) == 2


def test_what_each_letter_had_and_has(tmp_path):
    """The columns without a name say nothing, and the others say what changed."""
    rows = [
        [None, None, "January", None, "February", None],
        [None, None, "Amount", "%", "Amount", "%"],
        ["Lima", "Port", 11, 25, 31, 47],
        ["Cusco", "City", 17, 29, 37, 53],
    ]
    moved = [[None, *row] for row in rows]

    comparison, change = compare_tables(tmp_path, rows, moved)
    text = render(comparison)

    assert change.sheets[0].whole_move == 1
    assert 'D was "January › %", and now it is "January › Amount"' in text
    assert 'F was "February › %", and now it is "February › Amount"' in text
    assert 'was "(no header)", and now it is "(no header)"' not in text


def test_a_long_list_of_letters_says_how_many_are_left(tmp_path):
    names = [f"Item {chr(65 + n)}" for n in range(20)]

    comparison, _ = compare_tables(
        tmp_path, make_table(["City", *names]), make_table(["City", "New", *names])
    )

    assert "Careful if you read by letter: 20 letters" in render(comparison)
    assert "And 8 letters more: see them with --json" in render(comparison)


def test_a_name_that_repeats_is_not_new_and_gone(tmp_path):
    before = make_table(["City", "A", "Label", "B", "Label", "C", "Label", "D"])
    after = make_table(["City", "A", "Label", "C", "Label", "D", "Label"])

    _, change = compare_tables(tmp_path, before, after)
    [sheet] = change.sheets

    assert [column.name for column in sheet.gone] == ["B"]
    assert not sheet.new


@pytest.mark.parametrize(
    "row",
    [
        ["Tumbes", "n.d.", "n.d.", "n.d.", "n.d."],
        ["Tumbes", 5],
        ["Tumbes", None, None, 7, "n.d."],
        ["Tumbes", "-", 7, "[1]", "[2]"],
    ],
)
def test_a_first_row_with_missing_figures_is_not_a_header(tmp_path, row):
    rows = make_table(["City", "Sales", "Costs", "Taxes", "Profit"])

    _, change = compare_tables(tmp_path, rows, [rows[0], row, *rows[1:]])

    assert not change.is_change


# Sheets


def test_sheets_are_paired_by_their_content(tmp_path):
    income = make_table(["Item", "Wages", "Rent"], seed=2)
    income[1][0], income[2][0] = "Interest", "Fees"
    files = [
        save(tmp_path / "2023.xlsx", make_banks(BANKS), sheet="A", more={"B": income}),
        save(tmp_path / "2024.xlsx", income, sheet="1", more={"2": make_banks(BANKS)}),
    ]

    comparison = compare_files(files)
    [change] = comparison.changes

    pairs = [(sheet.before.sheet, sheet.after.sheet) for sheet in change.sheets]
    assert pairs == [("A", "2"), ("B", "1")]
    assert not change.moves_columns
    # A script that reads the first sheet takes the other one.
    assert change.is_other_form
    assert 'The sheets are in another order: "1", "2"' in render(comparison)


def test_new_and_gone_sheets(tmp_path):
    extra = {"Extra": make_table(["Year", "Rain", "Wind", "Sun"])}
    with_it = save(tmp_path / "2023.xlsx", make_banks(BANKS), more=extra)
    without = save(tmp_path / "2024.xlsx", make_banks(BANKS))
    again = save(tmp_path / "2025.xlsx", make_banks(BANKS), more=extra)

    text = render(compare_files([with_it, without, again]))

    assert 'This sheet is gone: "Extra"' in text
    assert 'New sheet: "Extra"' in text


# Never in silence


def test_another_report_is_not_a_list_of_changes(tmp_path):
    before = make_table(["City", "Sales", "Costs", "Taxes"])
    after = make_table(["Port", "Ships", "Crews", "Tons", "Days", "Fuel", "Docks"])

    comparison, change = compare_tables(tmp_path, before, after)

    assert change.moves_columns
    assert "It may be another report" in render(comparison)


def test_a_table_without_a_header_is_said(tmp_path):
    table = [["Lima", 11, 25], ["Cusco", 32, 47], ["Puno", 5, 61]]
    names = {"Names": make_table(["City", "Sales", "Costs"])}
    files = [
        save(tmp_path / f"{year}.xlsx", table, more=names) for year in (2023, 2024)
    ]

    assert 'Sheet "Data" of 2023.xlsx, 2024.xlsx: No header' in render(
        compare_files(files)
    )


def test_a_second_table_below_is_said(tmp_path):
    rows = make_table(["City", "Sales", "Costs"])
    rows += [[None], ["Port", "Ships", "Crews"], ["Callao", 1, 2]]

    comparison, _ = compare_tables(tmp_path, rows, rows)

    assert "the same form, in what could be compared" in render(comparison)
    assert "It has another header below" in render(comparison)


def test_missing_figures_are_not_another_header(tmp_path):
    rows = make_table(["City", "Sales", "Costs", "Taxes"])
    rows += [["Tumbes", "n.d.", "n.d.", "n.d."], ["Ancash", "-", "n.d.", "..."]]

    comparison, change = compare_tables(tmp_path, rows, rows)

    assert not change.is_change
    assert "another header" not in render(comparison)


def test_a_sheet_of_notes_is_only_compared_by_name(tmp_path):
    files = [
        save(
            tmp_path / f"{year}.xlsx",
            make_banks(BANKS),
            more={"Notes": [[f"Made in {year}."], ["Other " * year_text]]},
        )
        for year, year_text in ((2023, 1), (2024, 3))
    ]

    comparison = compare_files(files)

    assert not comparison.has_changes
    assert 'Sheet "Notes"' in render(comparison)


def test_a_file_that_cannot_be_read_is_said(tmp_path):
    save(tmp_path / "2023.xlsx", make_banks(BANKS))
    save(tmp_path / "2024.xlsx", make_banks(BANKS))
    (tmp_path / "2025.xlsx").write_text("not a workbook")

    comparison = compare_files(find_files([tmp_path]))

    assert [file.name for file in comparison.problems] == ["2025.xlsx"]
    assert "Not compared\n  2025.xlsx: " in render(comparison)


# The form of clean tables


@pytest.mark.parametrize(
    "rows",
    [
        [["name", "age"], ["Ana", 31], ["Luz", 25]],
        [["name", "city"], ["Ana", "Lima"], ["Luz", "Cusco"]],
        [["id", "name", "city"], [1, "Ana", "Lima"], [2, "Luz", "Cusco"]],
    ],
)
def test_the_header_of_a_clean_table(tmp_path, rows):
    form = describe(read_book(save(tmp_path / "clean.xlsx", rows)).sheets[0])

    assert [column.name for column in form.columns] == rows[0]
    assert form.header == (1, 1) and form.first_data_row == 2


def test_the_names_below_a_merged_title(tmp_path):
    """The rest of a merged title is not another title."""
    rows = [
        ["City", "All homes", None, None, None, "Rate"],
        [None, "Rented", None, "Owned", None, None],
        [None, "Number", "Amount", "Number", "Amount", None],
        ["Lima", 11, 25, 33, 41, 57],
        ["Cusco", 12, 27, 35, 48, 59],
    ]
    path = save(tmp_path / "a.xlsx", rows, merged=["B1:E1"])

    form = describe(read_book(path).sheets[0])

    assert [column.name for column in form.columns] == [
        "City",
        "All homes › Rented › Number",
        "All homes › Rented › Amount",
        "All homes › Owned › Number",
        "All homes › Owned › Amount",
        "Rate",
    ]


# The order


def test_the_order_comes_from_the_dates(tmp_path):
    for name in ("ventas_diciembre_2023", "ventas_enero_2024", "ventas_abril_2023"):
        save(tmp_path / f"{name}.xlsx", make_banks(BANKS))

    comparison = compare_files(find_files([tmp_path]))

    assert comparison.is_by_date
    assert [file.name for file in comparison.files] == [
        "ventas_abril_2023.xlsx",
        "ventas_diciembre_2023.xlsx",
        "ventas_enero_2024.xlsx",
    ]


def test_without_dates_the_order_is_by_name(tmp_path):
    for number in (10, 2, 1):
        save(tmp_path / f"part {number}.xlsx", make_table(["City", "Sales", "Costs"]))

    comparison = compare_files(find_files([tmp_path]))

    assert [f.name for f in comparison.files] == [
        "part 1.xlsx",
        "part 2.xlsx",
        "part 10.xlsx",
    ]
    assert "In the order of their names" in render(comparison)


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("report 2024", (2024, 0)),
        ("report 2024-05-31", (2024, 5)),
        ("report 202411", (2024, 11)),
        ("report 03-2024", (2024, 3)),
        ("Al 30 de junio de 2024", (2024, 6)),
        ("B-2201", None),
        ("report", None),
    ],
)
def test_find_latest_year_month(text, expected):
    assert find_latest_year_month(text) == expected


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("Ventas 2024", "ventas #"),
        ("Al 31 de diciembre de 2024", "al #"),
        ("Jan-Mar 25", "#"),
        ("2024-05-31", "#"),
        ("Section 965", "section 965"),
    ],
)
def test_hide_periods(text, expected):
    assert hide_periods(text) == expected


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("Ventas (En miles de soles)", "miles de soles"),
        ("Money amounts are in thousands of dollars", "thousands of dollars"),
        ("Cities of more than 2 million people", None),
    ],
)
def test_find_unit_phrase(text, expected):
    found = find_unit_phrase(text)
    assert (found or "").removeprefix("En ") == (expected or "")


# The command


def test_the_example_of_the_readme(tmp_path):
    def make(regions):
        rows = make_banks(regions)
        rows[3] = ["City", *["Units", "Amount"] * len(regions)]
        return rows

    for year in (2022, 2023, 2024):
        regions = ["North", "Central", "South", "East"] if year == 2024 else BANKS
        save(tmp_path / f"sales_{year}.xlsx", make(regions), sheet="Sales")
    readme = (Path(__file__).parent.parent / "README.md").read_text("utf-8")
    example = readme.partition("3 files compared")[2].partition("```")[0].strip()

    assert example in render(compare_files(find_files([tmp_path])))


def test_find_files_skips_what_is_not_a_report(tmp_path):
    for name in ("b.XLS", "a.xlsx", "~$a.xlsx", "notes.txt", ".hidden.xlsx"):
        (tmp_path / name).touch()

    assert [path.name for path in find_files([tmp_path])] == ["a.xlsx", "b.XLS"]


def run(*arguments):
    return CliRunner().invoke(app, ["compare", *map(str, arguments)])


def test_the_exit_code_says_if_something_changed(tmp_path):
    first = save(tmp_path / "2023.xlsx", make_banks(BANKS))
    same = save(tmp_path / "2024.xlsx", make_banks(BANKS, seed=5))
    other = save(tmp_path / "2025.xlsx", make_banks(["North", "East"]))
    damaged = tmp_path / "2026.xlsx"
    damaged.write_text("not a workbook")

    assert run(first, same).exit_code == 0
    assert run(tmp_path / "2024.xlsx", other).exit_code == 1
    assert run(tmp_path).exit_code == 2
    assert damaged.name in run(tmp_path).stdout


def test_one_file_is_not_enough(tmp_path):
    result = run(save(tmp_path / "2023.xlsx", make_banks(BANKS)))

    assert result.exit_code == 2
    assert "It needs two or more" in result.stderr


def test_people_and_agents_get_the_same_facts(tmp_path):
    save(tmp_path / "2023.xlsx", make_banks(BANKS))
    save(tmp_path / "2024.xlsx", make_banks(["Pacific", *BANKS]))

    people = " ".join(run(tmp_path).stdout.split())
    agents = " ".join(run(tmp_path, "--ai").stdout.split())

    assert people == agents
    assert 'B:C "Pacific": Local, Foreign' in people


def test_json_has_every_column(tmp_path):
    save(tmp_path / "2023.xlsx", make_banks(BANKS))
    save(tmp_path / "2024.xlsx", make_banks(["Pacific", *BANKS]))

    data = json.loads(run(tmp_path, "--json").stdout)

    assert data["has_changes"] and data["order"] == "date"
    assert [file["form"] for file in data["files"]] == [1, 2]
    [sheet] = data["changes"][0]["sheets"]
    assert sheet["new"][0] == {"column": "B", "name": ["Pacific", "Local"]}
    assert len(sheet["moved"]) == 6
    assert sheet["moved"][0] == {
        "name": ["North", "Local"],
        "before": "B",
        "now": "D",
    }
    assert data == as_data(compare_files(find_files([tmp_path])))
