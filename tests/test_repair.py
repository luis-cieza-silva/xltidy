import json

import pytest
from typer.testing import CliRunner

from driftmend.check import Kind
from driftmend.cli import app
from driftmend.delivery import StateError, confirm, run_script, undo
from driftmend.outcome import Outcome
from driftmend.repair import NotRepairable, _use_reader, name_forms_file
from driftmend.run_view import render

from .scripts import BY_NAME, BY_PLACE, make_rows, move_sales, write

WITHOUT_HEADER = """
import pandas as pd


def transform(path):
    df = pd.read_excel(path, header=None)
    return pd.DataFrame({"place": df.iloc[1:, 0], "sales": df.iloc[1:, 1]})
"""


class Report:
    def __init__(self, folder):
        self.folder = folder
        self.script = folder / "transform.py"
        self.forms = folder / "transform_forms.py"
        self.out = folder / "table.csv"

    def run(self, year, rows, sheet="Data", **options):
        path = self.folder / f"{year}.xlsx"
        write(path, rows, sheet)
        return run_script(self.script, path, self.out, timeout=60, **options)

    def start(self, code):
        self.script.write_text(code)
        assert self.run(2022, make_rows()).outcome is Outcome.FIRST

    def read_sales(self):
        return [line.split(",")[1] for line in self.out.read_text().splitlines()[1:]]


@pytest.fixture
def report(tmp_path):
    return Report(tmp_path)


def use_other_name(rows, name="DEPARTMENT "):
    return [[name, *rows[0][1:]], *rows[1:]]


SALES = [str((n + 2) * 10 + 7) for n in range(8)]


@pytest.mark.parametrize(
    ("code", "rows", "sheet"),
    [
        pytest.param(BY_NAME, use_other_name(make_rows(more=7)), "Data", id="name"),
        pytest.param(BY_NAME, make_rows(more=7), "Data 2023", id="sheet"),
        pytest.param(BY_PLACE, move_sales(make_rows(more=7)), "Data", id="place"),
        pytest.param(
            WITHOUT_HEADER,
            [["A report"], [], *move_sales(make_rows(more=7))],
            "Data",
            id="rows",
        ),
    ],
)
def test_it_repairs_what_is_clear_and_still_reads_the_file_before(
    report, code, rows, sheet
):
    report.start(code)
    before = report.out.read_bytes()

    run = report.run(2023, rows, sheet, fix=True)

    assert run.outcome is Outcome.REPAIRED, render(run)
    assert report.read_sales() == SALES
    assert "from transform_forms import read_known" in report.script.read_text()
    assert report.run(2022, make_rows()).outcome is Outcome.DELIVERED
    assert report.out.read_bytes() == before


def test_without_fix_it_only_says_that_it_can_be_repaired(report):
    report.start(BY_NAME)

    run = report.run(2023, use_other_name(make_rows()))

    assert run.outcome is Outcome.STOPPED
    assert "use --fix" in render(run)
    assert report.script.read_text() == BY_NAME


def test_it_does_not_repair_a_doubt(report):
    report.start(BY_NAME)
    table = report.out.read_bytes()

    run = report.run(2023, use_other_name(make_rows(), "Place of birth"), fix=True)

    assert run.outcome is Outcome.STOPPED
    assert "It was not repaired. What changed is not clear." in render(run)
    assert report.script.read_text() == BY_NAME
    assert not report.forms.exists()
    assert report.out.read_bytes() == table


def test_a_repair_that_fails_its_test_changes_nothing(report):
    code = BY_NAME.replace(
        '    df = df[["Dep',
        "    top = pd.read_excel(path, sheet_name=0, nrows=1)\n"
        "    assert top.columns[0] == df.columns[0]\n"
        '    assert "2023" not in path\n'
        '    df = df[["Dep',
    )
    report.start(code)

    run = report.run(2023, use_other_name(make_rows()), fix=True)

    assert run.outcome is Outcome.STOPPED
    assert "did not pass its test" in run.repair_problem
    assert report.script.read_text() == code
    assert not report.forms.exists()


def test_a_second_repair_adds_another_form(report):
    report.start(BY_NAME)
    report.run(2023, use_other_name(make_rows(more=3)), fix=True)

    rows = move_sales(use_other_name(make_rows(more=7), "department"))
    run = report.run(2024, rows, "Data 2024", fix=True)

    assert run.outcome is Outcome.REPAIRED, render(run)
    assert report.read_sales() == SALES
    assert report.script.read_text().count("import read_known") == 1
    for year, name in ((2022, "Department"), (2023, "DEPARTMENT ")):
        again = report.run(year, use_other_name(make_rows(more=5), name))
        assert again.outcome is Outcome.DELIVERED, render(again)


def test_undo_goes_back_one_repair_each_time(report):
    report.start(BY_NAME)
    report.run(2023, use_other_name(make_rows()), fix=True)
    first = report.script.read_bytes(), report.forms.read_bytes()
    report.run(2024, use_other_name(make_rows(), "department"), fix=True)

    undo(report.script)
    assert (report.script.read_bytes(), report.forms.read_bytes()) == first

    run = undo(report.script)
    assert run.outcome is Outcome.UNDONE
    assert report.script.read_text() == BY_NAME
    assert not report.forms.exists()
    with pytest.raises(StateError, match="no repair"):
        undo(report.script)
    assert report.run(2025, make_rows()).outcome is Outcome.DELIVERED


def test_undo_does_not_lose_what_was_edited_later(report):
    report.start(BY_NAME)
    report.run(2023, use_other_name(make_rows()), fix=True)
    edited = report.script.read_text() + "\n# mine\n"
    report.script.write_text(edited)

    with pytest.raises(StateError, match=r"transform\.py was edited"):
        undo(report.script)

    assert report.script.read_text() == edited


def test_it_does_not_write_over_a_file_of_the_user(report):
    report.start(BY_NAME)
    report.forms.write_text("MINE = 1\n")

    run = report.run(2023, use_other_name(make_rows()), fix=True)

    assert run.outcome is Outcome.STOPPED
    assert "is already another file" in run.repair_problem
    assert report.forms.read_text() == "MINE = 1\n"


def test_the_copy_that_is_tested_finds_the_modules_of_the_script(report):
    (report.folder / "names.py").write_text('NAMES = ["Department", "Sales"]\n')
    code = BY_NAME.replace("import pandas", "from names import NAMES\nimport pandas")
    report.start(code.replace("df = df[[", "df = df[NAMES]\n    df = df[["))

    run = report.run(2023, use_other_name(make_rows()), fix=True)

    assert run.outcome is Outcome.REPAIRED, render(run)


def test_the_commands(report):
    report.start(BY_NAME)
    write(report.folder / "2023.xlsx", use_other_name(make_rows()))
    script = str(report.script)
    file = str(report.folder / "2023.xlsx")

    fixed = CliRunner().invoke(
        app, ["run", script, file, "--out", str(report.out), "--fix", "--json"]
    )
    undone = CliRunner().invoke(app, ["undo", script])
    again = CliRunner().invoke(app, ["undo", script])

    assert fixed.exit_code == 0
    assert json.loads(fixed.output)["outcome"] == "repaired"
    assert json.loads(fixed.output)["changed"] == ["transform.py", "transform_forms.py"]
    assert undone.exit_code == 0
    assert "as it was before the repair" in undone.output
    assert again.exit_code == 1


@pytest.mark.parametrize(
    ("code", "problem"),
    [
        ("import pandas as pd\npd.read_excel(p, usecols=[0])", "usecols"),
        ("import pandas as pd\npd.read_excel(p, header=[0, 1])", "several header"),
        ("import pandas as pd\npd.read_excel(p, sheet_name=None)", "all the sheets"),
        ("import pandas as pd\npd.read_excel(p, **options)", "one by one"),
        ("import pandas as pd\npd.ExcelFile(p).parse(0)", "ExcelFile"),
        ("import polars as pl\npl.read_excel(p)", "does not call"),
        ("def f(:", "not Python"),
    ],
)
def test_what_it_does_not_know_how_to_repair(code, problem):
    with pytest.raises(NotRepairable, match=problem):
        _use_reader(code.encode(), "t_forms")


def test_it_changes_only_the_reading_and_keeps_the_line_ends():
    code = 'import pandas\r\nx = "ñ"; y = pandas.read_excel(p)\r\n'

    assert _use_reader(code.encode(), "t_forms").decode() == (
        "import pandas\r\n\r\nfrom t_forms import read_known\r\n"
        'x = "ñ"; y = read_known(p)\r\n'
    )


@pytest.mark.parametrize(
    ("name", "expected"),
    [
        ("transform.py", "transform_forms.py"),
        ("my-script.py", "my_script_forms.py"),
        ("2024.py", "_2024_forms.py"),
    ],
)
def test_the_name_of_the_file_of_the_forms_can_be_imported(tmp_path, name, expected):
    assert name_forms_file(tmp_path / name) == expected


JOINS_NAMES = """
import pandas as pd


def transform(path):
    raw = pd.read_excel(path, header=None)
    groups = raw.iloc[0].ffill()
    names = [f"{a} {b}" for a, b in zip(groups, raw.iloc[1])]
    df = raw.iloc[2:].set_axis(names, axis=1)
    return df[["Place nan", "South Sales"]]
"""


def make_groups(*groups, more=0):
    top, below = ["Place"], [None]
    for group in groups:
        top += [group, None]
        below += ["Sales", "Cost"]
    rows = make_rows(["Place", *below[1:]], more=more)[1:]
    return [top, below, *rows]


@pytest.mark.parametrize("groups", [("North", "SOUTH "), ("East", "North", "SOUTH ")])
def test_a_title_over_several_columns_has_another_name(report, groups):
    report.script.write_text(JOINS_NAMES)
    report.run(2022, make_groups("North", "South"))
    place = 2 * len(groups) - 1

    run = report.run(2023, make_groups(*groups, more=7), fix=True)

    assert run.outcome is Outcome.REPAIRED, render(run)
    assert report.read_sales() == [str((n + 2) * 10**place + 7) for n in range(8)]


FINDS_NAME = """
import pandas as pd


def transform(path):
    raw = pd.read_excel(path, header=None)
    place = list(raw.iloc[0]).index("Department")
    data = raw.iloc[1:]
    return pd.DataFrame({"place": data[place], "sales": data[1], "of": raw.iloc[0, 1]})
"""


def test_a_repair_does_not_write_over_a_row_of_data(report):
    def make(year, sales, more):
        rows = make_rows(["Department", "Sales", *"ABCD"], more=more)
        return [rows[0], [f"Year {year}", sales, *["(†)"] * 4], *rows[1:]]

    code = FINDS_NAME.replace("header=None", 'sheet_name="Data", header=None')
    report.script.write_text(code)
    report.run(2022, make(1970, 5, 0))

    run = report.run(2023, make(1970, 5, 7), "Data of the year", fix=True)
    assert run.outcome is Outcome.REPAIRED, render(run)
    rows = make(1972, 6, 9)
    run = report.run(2024, rows, "Data of the year", accept_doubts=True)

    assert run.outcome is Outcome.WITH_DOUBTS, render(run)
    assert report.out.read_text().splitlines()[1] == "Year 1972,6,Sales"


def test_a_script_that_reads_the_year_of_a_name_gets_the_new_one(report):
    report.script.write_text(FINDS_NAME)
    report.run(2022, make_rows(["Department", "Sales 2022", "Cost"]))
    rows = make_rows(["DEPARTMENT ", "Sales 2023", "Cost"], more=7)

    run = report.run(2023, rows, fix=True)

    assert run.outcome is Outcome.REPAIRED, render(run)
    assert report.out.read_text().splitlines()[1].endswith(",27,Sales 2023")


def test_a_title_in_two_lines_is_now_in_one(report):
    code = JOINS_NAMES.replace(
        "groups = raw.iloc[0].ffill()",
        "groups = raw.iloc[:2].ffill(axis=1).fillna('').agg(' '.join)",
    )
    code = code.replace("raw.iloc[1])", "raw.iloc[2])").replace("iloc[2:]", "iloc[3:]")
    code = code.replace(
        '"Place nan", "South Sales"', '"Place  nan", "South region Cost"'
    )
    names = [None, "Sales", "Cost", "Sales", "Cost"]

    def make(*lines, more):
        return [*lines, names, *make_rows(["Place", *names[1:]], more=more)[1:]]

    before = [["Place", "North", None, "South", None], [None, "region", None, "region"]]
    after = [["Place", "North\nregion", None, "South\nregion", None], [None] * 5]
    report.script.write_text(code)
    report.run(2022, make(*before, more=0))

    run = report.run(2023, make(*after, more=7), fix=True)

    assert run.outcome is Outcome.REPAIRED, render(run)
    assert report.read_sales()[0] == str(2 * 10**4 + 7)


def test_two_columns_with_the_same_name_keep_the_names_of_pandas(report):
    code = BY_NAME.replace('"Sales"', '"Sales.1"')
    report.script.write_text(code)
    report.run(2022, make_rows(["Department", "Sales", "Sales"]))

    rows = make_rows(["DEPARTMENT ", "Sales", "Sales"], more=7)
    run = report.run(2023, rows, fix=True)

    assert run.outcome is Outcome.REPAIRED, render(run)
    assert report.read_sales()[0] == "207"


OTHER_NAME = ["Department", "Total income", "Cost"]


def stop_with_other_name(report, name="Total income", **options):
    report.start(BY_NAME)
    rows = make_rows(["Department", name, "Cost"], more=7)
    return report.run(2023, rows, **options)


@pytest.mark.parametrize("fix", [True, False])
def test_it_asks_and_repairs_only_after_it_is_confirmed(report, fix):
    run = stop_with_other_name(report, fix=fix)

    assert run.outcome is Outcome.STOPPED
    assert report.script.read_text() == BY_NAME
    text = render(run)
    assert '"Sales" (column B)' in text
    assert 'seems to be now "Total income" (column B)' in text
    assert "drm confirm transform.py" in text

    run = confirm(report.script)

    assert run.outcome is Outcome.REPAIRED, render(run)
    assert "Confirmed as the same data" in render(run)
    assert report.read_sales()[0] == "27"
    rows = make_rows(OTHER_NAME, more=9)
    assert report.run(2024, rows).outcome is Outcome.DELIVERED
    assert report.run(2022, make_rows()).outcome is Outcome.DELIVERED


def move_with_other_name(*names, more=7):
    rows = make_rows(more=more)
    header = ["Seller", *names, *rows[0][1:]]
    return [header, *(["Ana", *[r[0]] * len(names), *r[1:]] for r in rows[1:])]


@pytest.mark.parametrize("fix", [True, False])
def test_it_asks_for_a_column_that_moved_and_has_a_longer_name(report, fix):
    report.start(BY_NAME)
    run = report.run(2023, move_with_other_name("Department name"), fix=fix)

    assert run.outcome is Outcome.STOPPED
    assert report.script.read_text() == BY_NAME
    [guess] = run.guesses
    assert (guess.before, guess.before_letter) == ("Department", "A")
    assert (guess.after, guess.after_letter) == ("Department name", "B")

    run = confirm(report.script)

    assert run.outcome is Outcome.REPAIRED, render(run)
    assert report.read_sales() == SALES
    assert report.out.read_text().startswith("Department,Sales")
    rows = move_with_other_name("Department name", more=9)
    assert report.run(2024, rows).outcome is Outcome.DELIVERED
    assert report.run(2022, make_rows()).outcome is Outcome.DELIVERED


TAKES_BY_PLACE = """
import pandas as pd


def transform(path):
    return pd.read_excel(path).iloc[:, [0, 1]]
"""


@pytest.mark.parametrize("name", ["Department name", "Dept."])
def test_a_new_name_in_the_table_is_said_once(report, name):
    report.start(TAKES_BY_PLACE)
    rows = make_rows([name, "Sales", "Cost"], more=7)
    run = report.run(2023, rows)

    assert run.outcome is Outcome.STOPPED
    [finding] = run.check.findings
    assert finding.kind is Kind.TABLE_NAME
    assert f'"Department" is now "{name}"' in finding.text
    assert "the table gets the new name" in finding.text
    assert run.can_be_repaired is (name == "Dept.")
    assert bool(run.guesses) is not run.can_be_repaired

    run = confirm(report.script) if run.guesses else report.run(2023, rows, fix=True)

    assert run.outcome is Outcome.REPAIRED, render(run)
    assert "gets the new name" not in render(run)
    assert report.out.read_text().startswith("Department,Sales")
    assert report.read_sales() == SALES


def test_another_change_in_the_table_is_still_said(report):
    report.start(TAKES_BY_PLACE)
    rows = make_rows(["Department name", "Cost", "Sales"], more=7)
    run = report.run(2023, rows)

    kinds = [finding.kind for finding in run.check.findings]
    assert kinds.count(Kind.TABLE_NAME) == 1
    assert Kind.PLACE in kinds
    assert 'has a new column "Cost"' in render(run)


def test_it_does_not_choose_between_two_columns_with_the_same_texts(report):
    report.start(BY_NAME)
    rows = move_with_other_name("Department of origin", "Department of destination")
    run = report.run(2023, rows)

    assert run.outcome is Outcome.STOPPED
    assert not run.guesses


def test_what_was_confirmed_can_be_undone(report):
    stop_with_other_name(report)
    confirm(report.script)

    undo(report.script)

    assert report.script.read_text() == BY_NAME
    assert not report.forms.exists()


def test_it_cannot_be_confirmed_twice(report):
    stop_with_other_name(report)
    confirm(report.script)

    with pytest.raises(StateError, match="nothing to confirm"):
        confirm(report.script)


def test_it_does_not_confirm_for_a_script_that_was_edited(report):
    stop_with_other_name(report)
    report.script.write_text(BY_NAME + "# edited")

    with pytest.raises(StateError, match="was edited"):
        confirm(report.script)


def test_it_does_not_ask_if_the_answer_is_not_enough(report):
    def make(unit, name, more=0):
        rows = make_rows(["Department", name, "Cost"], more=more)
        return [[f"Sales by department ({unit})"], [], *rows]

    code = BY_NAME.replace('"Data")', '"Data", header=2)')
    report.script.write_text(code)
    report.run(2022, make("in thousands of dollars", "Sales"))

    rows = make("in millions of dollars", "Total income", 7)
    run = report.run(2023, rows)

    assert run.outcome is Outcome.STOPPED
    assert not run.guesses
    with pytest.raises(StateError, match="nothing to confirm"):
        confirm(report.script)


def test_it_asks_again_after_another_repair(report):
    stop_with_other_name(report)
    confirm(report.script)

    rows = make_rows(["Department", "Net revenue", "Cost"], more=9)
    run = report.run(2024, rows, fix=True)
    assert run.outcome is Outcome.STOPPED
    assert [guess.after for guess in run.guesses] == ["Net revenue"]

    assert confirm(report.script).outcome is Outcome.REPAIRED
    assert report.read_sales()[0] == "29"
    rows = make_rows(OTHER_NAME, more=8)
    assert report.run(2025, rows).outcome is Outcome.DELIVERED


def test_it_says_that_the_name_of_before_is_in_another_column(report):
    report.script.write_text(BY_PLACE.replace("iloc[:, 1]", "iloc[:, 2]"))
    report.run(2022, make_rows(["Department", "Sales 2021", "Sales 2022"]))
    rows = make_rows(["Department", "Sales 2022", "Sales 2023"], more=7)
    rows = [["Region", *rows[0]], *[["North", *row] for row in rows[1:]]]

    run = report.run(2023, rows)

    assert [guess.after for guess in run.guesses] == ["Sales 2023"]
    assert "The name of before is now in column C." in render(run)


def test_it_does_not_ask_for_what_it_cannot_repair(report):
    code = BY_NAME.replace('df[["Department", "Sales"]]', 'df[["Department", "2022"]]')
    report.script.write_text(code)
    report.run(2022, make_rows(["Department", "2022", "Cost"]))

    run = report.run(2023, make_rows(["Region name", "2023", "Cost"], more=7))

    assert run.outcome is Outcome.STOPPED
    assert not run.guesses
