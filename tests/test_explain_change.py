import pytest

from driftmend.compare import compare_files
from driftmend.explain_change import explain_comparison

from .test_compare import BANKS, compare_tables, make_banks, make_table, save
from .test_explain_run import show


def explain(folder, before, after):
    comparison, _ = compare_tables(folder, before, after)
    return show(explain_comparison(comparison))


def test_new_and_moved_columns(tmp_path):
    text = explain(tmp_path, make_banks(BANKS), make_banks(["Pacific", *BANKS]))

    assert "2 files compared: 2 different forms\n" in text
    assert "What changed in r-2024.xlsx, compared with r-2023.xlsx\n" in text
    assert "  1.  2 columns are new\n" in text
    assert 'Which           B:C "Pacific": Local, Foreign\n' in text
    assert "  2.  The whole table" not in text
    assert "6 columns are in another place\n" in text
    assert 'B:G is now D:I: from "North" to "East"\n' in text
    assert 'Example         B:C was "North", and now it is "Pacific"\n' in text


def test_what_changed_in_several_sheets_is_said_once(tmp_path):
    def write(year, header):
        rows = {name: make_table(header, seed=year) for name in ("A", "B", "C")}
        more = {name: rows[name] for name in ("B", "C")}
        return save(tmp_path / f"r-{year}.xlsx", rows["A"], sheet="A", more=more)

    files = [
        write(2022, ["City", "Sales", "Cost"]),
        write(2023, ["City", "Sales", "Tax", "Cost"]),
        write(2024, ["City", "Sales", "Tax", "Fee", "Cost"]),
    ]

    text = show(explain_comparison(compare_files(files)))

    assert text.count("1 column is new") == 2
    assert text.count("Where           all 3 sheets") == 4
    assert text.count("A script that takes a column by its letter") == 1


@pytest.mark.parametrize(
    ("after", "title"),
    [
        (make_banks(BANKS[:2]), "2 columns are gone"),
        (make_banks(BANKS, unit="dollars"), "The unit is another one"),
        ([[None], *make_banks(BANKS)], "The table starts in another row"),
        ([[None, *row] for row in make_banks(BANKS)], "The whole table moved 1 column"),
        (make_banks(["north", *BANKS[1:]]), "names written in another way"),
        (make_banks(["North ", *BANKS[1:]]), "other spaces in the name"),
        (make_banks(["Alfin", *BANKS[1:]]), "it may be other data"),
        (make_table(["City", "Tax", "Fee", "Cost"]), "It may be another report"),
    ],
)
def test_each_change_has_its_words(tmp_path, after, title):
    assert title in explain(tmp_path, make_banks(BANKS), after)


def test_sheets_that_are_new_or_lost(tmp_path):
    rows, other = make_banks(BANKS), make_table(["City", "Tax", "Fee"])
    files = [
        save(tmp_path / "r-2023.xlsx", rows, more={"Old": other}),
        save(tmp_path / "r-2024.xlsx", rows, more={"One": make_table(["X", "Y"])}),
    ]

    text = show(explain_comparison(compare_files(files)))

    assert "sheet" in text and '"One"' in text


def test_the_same_form(tmp_path):
    text = explain(tmp_path, make_banks(BANKS), make_banks(BANKS, 2024, seed=7))

    assert "2 files compared: all have the same form\n" in text
    assert "What changed" not in text


def test_many_files_are_not_listed_one_by_one(tmp_path):
    files = [
        save(tmp_path / f"r-{y}.xlsx", make_banks(BANKS)) for y in range(2010, 2016)
    ]
    files.append(save(tmp_path / "r-2016.xlsx", make_banks(BANKS[:2])))

    text = show(explain_comparison(compare_files(files)))

    assert "Form 1: r-2010.xlsx to r-2015.xlsx, 6 files\n" in text
    assert "Form 2 is the newest" in text


def test_long_lists_and_names_are_cut(tmp_path):
    header = ["City", *(f"{'long name ' * 30}{n}" for n in range(9))]
    after = [
        header[0],
        *(name for n in range(1, 10) for name in (header[n], f"new {n}")),
    ]

    text = explain(tmp_path, make_table(header), make_table(after))

    assert "more: use --ai to see all" in text
    assert max(len(line) for line in text.split("\n")) <= 100


def test_a_file_that_cannot_be_read_is_said(tmp_path):
    bad = tmp_path / "r-2024.xlsx"
    bad.write_text("not a workbook")

    text = show(
        explain_comparison(
            compare_files([save(tmp_path / "r.xlsx", make_banks(BANKS)), bad])
        )
    )

    assert "Only one file could be read" in text
    assert "Not compared\n  r-2024.xlsx:" in text
