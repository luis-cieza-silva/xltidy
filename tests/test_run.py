import json
from pathlib import Path

import pytest
from typer.testing import CliRunner

from driftmend.check import Verdict
from driftmend.cli import app
from driftmend.delivery import StateError, accept, find_difference, run_script
from driftmend.outcome import Outcome, read_record
from driftmend.run_view import render
from driftmend.state import State

from .scripts import (
    BY_NAME,
    BY_PLACE,
    ONLY_NUMBERS,
    PLACES,
    make_rows,
    move_sales,
    save_as_text,
    write,
)


class Report:
    def __init__(self, folder):
        self.folder = folder
        self.script = folder / "transform.py"
        self.out = folder / "table.csv"

    def edit(self, code):
        self.script.write_text(code)

    def write(self, year, rows, sheet="Data", folder=""):
        path = self.folder / folder / f"{year}.xlsx"
        path.parent.mkdir(exist_ok=True)
        write(path, rows, sheet)
        return path

    def run(self, year, rows, sheet="Data", **options):
        return run_script(
            self.script, self.write(year, rows, sheet), self.out, timeout=60, **options
        )


@pytest.fixture
def report(tmp_path):
    return Report(tmp_path)


def test_the_first_table_and_the_next_one(report):
    report.edit(BY_NAME)

    first = report.run(2022, make_rows())
    second = report.run(2023, make_rows(more=7))

    assert first.outcome is Outcome.FIRST
    assert second.outcome is Outcome.DELIVERED
    assert second.compared_with == "2022.xlsx"
    lines = report.out.read_text().splitlines()
    assert lines[:2] == ["Department,Sales", "Amazonas,27"]
    assert len(lines) == len(PLACES) + 1


@pytest.mark.parametrize("code", [BY_NAME, BY_PLACE])
def test_it_stops_and_does_not_touch_the_table(report, code):
    report.edit(code)
    report.run(2022, make_rows())
    before = report.out.read_bytes()
    after = move_sales(make_rows(["Dept.", "Sales", "Cost"], more=7))

    run = report.run(2023, after)

    assert run.outcome is Outcome.STOPPED
    assert run.check.verdict is Verdict.AFFECTED
    assert report.out.read_bytes() == before
    names = {path.name for path in report.folder.iterdir()}
    assert names == {
        ".driftmend",
        "transform.py",
        "table.csv",
        "2022.xlsx",
        "2023.xlsx",
    }


def test_it_says_how_old_the_table_that_stayed_is(report):
    report.edit(BY_NAME)
    broken = make_rows(["Dept.", "Sales", "Cost"], more=7)
    report.run(2022, make_rows())
    good = report.run(2023, make_rows(more=5))

    once = report.run(2024, broken)
    twice = report.run(2025, broken)

    assert good.last_delivery is None
    assert once.last_delivery.file == "2023.xlsx"
    assert once.last_delivery.when == good.when
    text = f"Last delivered there: 2023.xlsx, on {good.when[:10]}."
    assert f"{text}\n" in render(once)
    assert f"{text} Stopped 2 times since then." in render(twice)


def test_the_table_that_stayed_is_the_one_of_that_place(report):
    report.edit(BY_NAME)
    broken = make_rows(["Dept.", "Sales", "Cost"], more=7)
    report.run(2022, make_rows())
    State(report.script).start_run()
    first, report.out = report.out, report.folder / "other.csv"

    assert report.run(2023, broken).last_delivery is None
    report.out.write_text("Of another program\n")
    assert report.run(2023, broken).last_delivery is None
    report.out = first
    run = report.run(2023, broken)
    assert (run.last_delivery.file, run.last_delivery.stops) == ("2022.xlsx", 1)
    first.unlink()
    assert report.run(2023, broken).last_delivery is None


def test_the_script_is_corrected_by_adding(report):
    report.edit(BY_NAME)
    report.run(2022, make_rows())
    after = make_rows(["Dept.", "Sales", "Cost"], more=7)
    assert report.run(2023, after).outcome is Outcome.STOPPED

    names = '    df = df.rename(columns={"Dept.": "Department"})\n    df = df[['
    report.edit(BY_NAME.replace("    df = df[[", names))

    assert report.run(2023, after).outcome is Outcome.DELIVERED
    assert "Amazonas,27" in report.out.read_text()
    assert report.run(2024, make_rows(more=9)).outcome is Outcome.DELIVERED
    assert len(State(report.script).list_forms()) == 2


def test_the_script_is_corrected_by_replacing(report):
    report.edit(BY_NAME)
    report.run(2022, make_rows())
    after = make_rows(["Dept.", "Sales", "Cost"], more=7)

    report.edit(BY_NAME.replace("Department", "Dept."))
    run = report.run(2023, after)

    assert run.outcome is Outcome.STOPPED
    assert run.broken[0].file == "2022.xlsx"
    assert run.broken[0].error.type == "KeyError"
    with pytest.raises(StateError, match="does not read a file of before"):
        accept(report.script)


def test_a_change_in_the_script_that_changes_a_table_of_before(report):
    report.edit(BY_NAME)
    report.run(2022, make_rows())
    report.edit(BY_NAME.replace(".sum()", ".sum() * 1").replace("Sales", "Cost"))

    run = report.run(2023, make_rows(more=7))

    assert run.outcome is Outcome.STOPPED
    assert 'does not have the column "Sales"' in run.broken[0].difference
    assert accept(report.script).outcome is Outcome.ACCEPTED
    assert report.run(2024, make_rows(more=9)).outcome is Outcome.DELIVERED


def test_accept_delivers_that_table_and_asks_no_more(report):
    report.edit(BY_NAME)
    report.run(2022, make_rows())
    code = BY_PLACE.replace('"sales": df.iloc[:, 1]', '"sales": df.iloc[:, 2]')
    report.edit(code)
    State(report.script)
    report.script = report.folder / "other.py"
    report.edit(code)
    header = ["Department", "Sales", "Total expenses"]
    report.run(2022, make_rows())

    stopped = report.run(2023, make_rows(header, more=7))
    assert stopped.outcome is Outcome.STOPPED
    assert stopped.check.verdict is Verdict.NOT_SURE
    done = accept(report.script)

    assert done.outcome is Outcome.ACCEPTED
    assert "Amazonas,207" in report.out.read_text()
    assert report.run(2024, make_rows(header, more=9)).outcome is Outcome.DELIVERED
    with pytest.raises(StateError, match="no stopped table"):
        accept(report.script)


def test_accept_after_the_script_was_edited(report):
    report.edit(BY_PLACE)
    report.run(2022, make_rows())
    before = report.out.read_bytes()
    report.run(2023, move_sales(make_rows(more=7)))
    report.edit(BY_PLACE + "\n# edited\n")

    with pytest.raises(StateError, match="was edited"):
        accept(report.script)

    assert report.out.read_bytes() == before


def test_accept_the_table_of_a_new_unit(report):
    def add_unit(unit, rows):
        return [["Sales by department"], [f"In {unit} of dollars"], [], *rows]

    report.edit(BY_PLACE.replace("(path)\n", "(path, header=3)\n"))
    report.run(2022, add_unit("thousands", make_rows()))

    run = report.run(2023, add_unit("millions", make_rows(more=7)))
    assert run.check.verdict is Verdict.AFFECTED
    accept(report.script)

    run = report.run(2024, add_unit("millions", make_rows(more=9)))
    assert run.outcome is Outcome.DELIVERED


def test_it_stops_if_the_script_loses_figures_saved_as_text(report):
    report.edit(ONLY_NUMBERS)
    report.run(2022, make_rows())
    before = report.out.read_bytes()

    run = report.run(2023, save_as_text(make_rows(more=7), (2, 1), (5, 1)))

    assert run.outcome is Outcome.STOPPED
    assert "2 figures are saved as text (B3 and B6)" in render(run)
    assert report.out.read_bytes() == before


def test_doubts_can_be_accepted_before(report):
    report.edit(BY_PLACE)
    report.run(2022, make_rows())
    header = ["Department", "Total income", "Cost"]

    run = report.run(2023, make_rows(header, more=7), accept_doubts=True)

    assert run.outcome is Outcome.WITH_DOUBTS
    assert "Amazonas,27" in report.out.read_text()
    assert len(State(report.script).list_forms()) == 1
    moved = move_sales(make_rows(more=7))
    run = report.run(2024, moved, accept_doubts=True)
    assert run.outcome is Outcome.STOPPED


def test_the_last_years_of_a_table(report):
    report.edit(BY_PLACE)

    def make_years(first):
        return make_rows(["Department", *(f"Sales {first + n}" for n in range(5))])

    assert report.run(2010, make_years(2006)).outcome is Outcome.FIRST
    assert report.run(2020, make_years(2016)).outcome is Outcome.STOPPED
    accept(report.script)
    assert report.run(2021, make_years(2017)).outcome is Outcome.STOPPED


def test_a_folder_of_earlier_years(report):
    report.edit(BY_NAME)
    report.write(2019, make_rows(more=1), folder="old")
    report.write(2020, make_rows(more=2), folder="old")
    report.write(2021, make_rows(["Region", "Sales", "Cost"]), folder="old")
    extra = [[*row, "Note" if not n else "x"] for n, row in enumerate(make_rows())]
    report.write(2022, extra, folder="old")

    run = report.run(2023, extra, earlier=report.folder / "old")

    assert run.outcome is Outcome.DELIVERED
    assert run.compared_with == "2022.xlsx"
    assert run.earlier == 3
    assert [name for name, _ in run.left_out] == ["2021.xlsx"]
    forms = State(report.script).list_forms()
    assert [form.example.file.name for form in forms] == ["2022.xlsx", "2020.xlsx"]
    assert [form.last.file.name for form in forms] == ["2023.xlsx", "2020.xlsx"]


def test_an_earlier_year_that_the_script_reads_badly(report):
    report.edit(BY_PLACE.replace("df.iloc[:, 1]", "df.iloc[:, 2]"))
    report.write(2019, make_rows(more=1), folder="old")
    new = move_sales(make_rows(more=2))
    report.write(2020, new, folder="old")

    run = report.run(2021, new, earlier=report.folder / "old")

    assert run.outcome is Outcome.DELIVERED
    assert (run.earlier, run.first_earlier) == (1, "2020.xlsx")
    assert [name for name, _ in run.left_out] == ["2019.xlsx"]


def test_two_scripts_in_a_folder(report):
    report.edit(BY_NAME)
    report.run(2022, make_rows())
    report.script = report.folder / "other.py"
    report.edit(BY_PLACE)

    assert report.run(2022, make_rows()).outcome is Outcome.FIRST


def test_a_script_that_cannot_be_checked_says_it_the_first_day(report):
    report.edit(
        "import openpyxl\nimport pandas as pd\n\n\ndef transform(path):\n"
        "    rows = list(openpyxl.load_workbook(path).active.values)\n"
        "    return pd.DataFrame(rows[1:], columns=rows[0])\n"
    )

    run = report.run(2022, make_rows())

    assert run.outcome is Outcome.STOPPED
    assert "did not read the file with pandas" in run.check.problem
    assert not report.out.exists()


def test_the_table_has_no_row_numbers_and_keeps_the_names(report):
    filtered = 'df[df["Sales"] > 40].sort_values("Sales", ascending=False)'
    grouped = 'df.groupby("Department")[["Sales"]].sum()'
    tables = []
    for number, use in enumerate((filtered, grouped)):
        report.script = report.folder / f"script{number}.py"
        code = BY_NAME.replace('df.groupby("Department", as_index=False).sum()', use)
        report.edit(code)
        report.run(2022, make_rows())
        tables.append(report.out.read_text().splitlines())

    assert tables[0][0] == tables[1][0] == "Department,Sales"
    assert tables[0][1] == "Ucayali,90"


@pytest.mark.parametrize("empty", [[4], [3, 6]])
def test_the_numbers_of_the_rows_are_not_a_column(report, empty):
    use = 'df.dropna(subset=["Sales"])'
    report.edit(BY_NAME.replace('df.groupby("Department", as_index=False).sum()', use))
    rows = make_rows()
    for row in empty:
        rows[row][1] = None

    complete = report.run(2022, make_rows())
    with_gaps = report.run(2023, rows)
    complete_again = report.run(2024, make_rows(more=7))

    assert complete.outcome is Outcome.FIRST
    assert with_gaps.outcome is Outcome.DELIVERED, render(with_gaps)
    assert with_gaps.rows == complete.rows - len(empty)
    assert complete_again.outcome is Outcome.DELIVERED, render(complete_again)


def test_numbers_that_are_left_out_of_the_table_are_said(report):
    turned = 'pd.DataFrame({"Sales": list(df["Sales"][:2])}, index=[2021, 2022])'
    code = BY_NAME.replace('df.groupby("Department", as_index=False).sum()', turned)
    report.edit(code)

    run = report.run(2022, make_rows())

    assert run.outcome is Outcome.FIRST
    assert "2021, 2022" in render(run)
    assert "reset_index" in render(run)


def test_a_file_that_is_not_excel(report):
    report.edit(BY_NAME)
    report.run(2022, make_rows())
    before = report.out.read_bytes()
    page = report.folder / "2023.xlsx"
    page.write_text("<html>Not found</html>")

    run = run_script(report.script, page, report.out)

    assert run.outcome is Outcome.STOPPED
    assert "2023.xlsx could not be compared" in run.check.problem
    assert report.out.read_bytes() == before
    with pytest.raises(StateError, match="without a table"):
        accept(report.script)


def test_what_is_kept_does_not_go_to_git(report):
    report.edit(BY_NAME)
    report.run(2022, make_rows())

    assert (report.folder / ".driftmend" / ".gitignore").read_text() == "*\n"


def test_where_it_is_kept(report, tmp_path_factory):
    root = tmp_path_factory.mktemp("state")
    report.edit(BY_NAME)

    report.run(2022, make_rows(), root=root)

    assert not (report.folder / ".driftmend").exists()
    assert len(State(report.script, root).list_forms()) == 1


@pytest.mark.parametrize(
    ("before", "after", "text"),
    [
        ("a,b\n1,2\n", "a,b\n1,2\n", ""),
        ("a\n0.3\n", "a\n0.30000000000000004\n", ""),
        ("a\n0.3\n", "a\n0.31\n", 'Row 1, "a": it was "0.3", now it is "0.31".'),
        ("a\nx\n", "a\n\n", 'Row 1, "a": it was "x"'),
        ("a\n1\n", "a\n1\n2\n", "It had 1 rows, and now it has 2."),
        ("a,b\n1,2\n", "b,a\n2,1\n", "Its columns are in another order."),
        ("a\n1\n", "a,b\n1,2\n", 'It has a new column "b".'),
    ],
)
def test_the_difference_of_two_tables(before, after, text):
    difference = find_difference(before.encode(), after.encode())

    assert difference.startswith(text) if text else not difference


def test_the_commands(report, monkeypatch):
    monkeypatch.chdir(report.folder)
    report.edit(BY_PLACE)
    report.write(2022, make_rows())
    report.write(2023, move_sales(make_rows(more=7)))

    def use(*options):
        return CliRunner().invoke(app, [str(option) for option in options])

    script = "transform.py"
    first = use("run", script, "2022.xlsx", "--out", "table.csv", "--ai")
    stopped = use("run", script, "2023.xlsx", "--out", "table.csv", "--ai")
    history = use("history", script)
    shown = use("show", script, 2)
    shown_for_ai = use("show", script, 2, "--ai")
    accepted = use("accept", script, "--json")

    assert first.exit_code == 0
    assert "First table: 8 rows of 2022.xlsx in table.csv." in first.output
    assert stopped.exit_code == 1
    assert "table.csv is as it was before." in stopped.output
    assert ".driftmend/transform.py/pending/table.csv" in stopped.output
    assert "stopped" in history.output
    assert stopped.output.strip() in shown_for_ai.output
    assert "Run 2, 20" in shown.output
    assert "table.csv was not updated: " in shown.output
    assert json.loads(accepted.output)["outcome"] == "accepted"
    assert use("run", script, "2022.xlsx", "--out", "table.xlsx").exit_code == 2
    assert use("show", script, 99).exit_code == 1
    assert use("accept", script).exit_code == 1

    Path("by_name.py").write_text(BY_NAME)
    script = "by_name.py"
    report.write(2024, make_rows(["Department", "Total income", "Cost"], more=9))
    use("run", script, "2022.xlsx", "--out", "table.csv")
    asked = use("run", script, "2024.xlsx", "--out", "table.csv", "--ai")
    assert "drm confirm by_name.py" in asked.output
    confirmed = use("confirm", script, "--json")
    assert confirmed.exit_code == 0
    assert json.loads(confirmed.output)["outcome"] == "repaired"
    assert use("confirm", script).exit_code == 1


def test_a_record_gives_back_its_run(report):
    report.edit(BY_NAME)
    path = report.write(2022, make_rows())
    first = run_script(report.script, path, report.out)
    rows = make_rows(["Department", "Total income", "Cost"], more=7)
    stopped = run_script(report.script, report.write(2023, rows), report.out)

    records = State(report.script).list_records()

    assert stopped.guesses and stopped.last_delivery and stopped.check.error
    assert [read_record(json.loads(json.dumps(r))) for r in records] == [first, stopped]


def test_a_record_of_another_version_is_shown_as_it_was_said():
    assert read_record({"number": 1, "when": "2026-12-30"}) is None
    assert read_record({"number": 1, "outcome": "stopped", "other": 1}) is None
