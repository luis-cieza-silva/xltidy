import json
import subprocess
import sys
from datetime import date

import pytest
from typer.testing import CliRunner

from driftmend._figures import COMMA, PERIOD, UNKNOWN, find_mark, read_figure
from driftmend.check import Kind, Verdict, check_script
from driftmend.cli import app
from driftmend.usage import read_usage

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


@pytest.fixture
def check(tmp_path):
    def run(code, before, after, names=("2023.xlsx", "2024.xlsx"), sheets="Data"):
        script = tmp_path / "transform.py"
        script.write_text(code)
        sheets = [sheets, sheets] if isinstance(sheets, str) else sheets
        paths = []
        for name, rows, sheet in zip(names, (before, after), sheets, strict=True):
            paths.append(tmp_path / name)
            write(paths[-1], rows, sheet)
        return check_script(script, *paths, timeout=60)

    return run


@pytest.mark.parametrize("code", [BY_NAME, BY_PLACE])
def test_new_figures_do_not_affect_it(check, code):
    result = check(code, make_rows(), make_rows(more=7))

    assert result.verdict is Verdict.NOT_AFFECTED
    assert not result.findings


def test_a_short_name_stops_it_and_is_clear(check):
    result = check(BY_NAME, make_rows(), make_rows(["Dept.", "Sales", "Cost"], more=7))

    assert result.verdict is Verdict.AFFECTED
    assert (result.error.type, result.error.line) == ("KeyError", 7)
    (finding,) = result.findings
    assert (finding.kind, finding.lines) == (Kind.NAME, (7, 8))
    assert finding.is_clear
    assert '"Department" is now "Dept."' in finding.text


@pytest.mark.parametrize(
    ("name", "shown"),
    [
        ("Department ", "Department[space]"),
        ("DEPARTMENT", "DEPARTMENT"),
        ("Department-", "Department-"),
    ],
)
def test_the_same_name_written_in_another_way(check, name, shown):
    after = make_rows([name, "Sales", "Cost"], more=7)

    result = check(BY_NAME, make_rows(), after)

    assert result.verdict is Verdict.AFFECTED
    (finding,) = result.findings
    assert (finding.kind, finding.lines) == (Kind.NAME, (7, 8))
    assert finding.is_clear
    assert f'"Department" is now "{shown}"' in finding.text
    result = check(BY_PLACE, make_rows(), after)
    assert result.verdict is Verdict.NOT_AFFECTED
    assert not result.findings


def test_a_name_that_only_makes_the_script_stop(check):
    code = (
        "import pandas as pd\n\n\n"
        "def transform(path):\n"
        "    df = pd.read_excel(path)\n"
        '    return df.drop(columns=["Cost"])\n'
    )
    after = make_rows(["Department", "Sales", "Cost "], more=7)

    result = check(code, make_rows(), after)

    assert result.verdict is Verdict.AFFECTED
    (finding,) = result.findings
    assert finding.lines == (6,) and finding.is_clear
    assert '"Cost" is now "Cost[space]"' in finding.text


def test_a_small_table_with_most_of_its_names_changed(check):
    after = move_sales(make_rows(["Dept.", "Sales", "Total expenses"], more=7))

    by_name, by_place = (
        check(code, make_rows(), after) for code in (BY_NAME, BY_PLACE)
    )

    assert by_name.verdict is by_place.verdict is Verdict.AFFECTED
    assert by_name.findings[0].is_clear
    assert [finding.kind for finding in by_place.findings] == [Kind.PLACE]


def test_another_report(check):
    after = make_rows(["Bank", "Loans", "Deposits"], [f"Bank {n}" for n in range(9)])

    for code in (BY_NAME, BY_PLACE):
        assert check(code, make_rows(), after).verdict is not Verdict.NOT_AFFECTED


@pytest.mark.parametrize(
    ("name", "hint"),
    [
        ("Sales on credit", '"Sales on credit" (50%)'),
        ("Slaes", '"Slaes" (80%)'),
        ("Income", None),
    ],
)
def test_the_most_alike_name_of_a_column_that_is_gone(check, name, hint):
    after = [[row[0], row[2], row[1]] for row in make_rows(more=7)]
    after[0] = ["Department", "Cost", name]

    result = check(BY_NAME, make_rows(), after)

    assert result.verdict is Verdict.AFFECTED
    [finding] = [f for f in result.findings if '"Sales" is gone' in f.text]
    assert not finding.is_clear
    if hint:
        assert f"The most alike new name is {hint}" in finding.text
    else:
        assert "alike" not in finding.text


def test_another_year_is_not_a_hint(check):
    code = BY_NAME.replace("Sales", "Sales 2019-20")
    before = make_rows(["Department", "Sales 2019-20", "Cost"])
    after = [[row[0], row[2], row[1]] for row in make_rows(more=7)]
    after[0] = ["Department", "Cost", "Sales 2023-24"]

    result = check(code, before, after)

    assert result.verdict is Verdict.AFFECTED
    assert not any("alike" in finding.text for finding in result.findings)


DAMAGED = "Jun\u00c3\u00adn"


def damage(rows, name=DAMAGED):
    return [[name if value == PLACES[0] else value for value in row] for row in rows]


def test_damaged_letters_need_review(check):
    before = damage(make_rows(), "Junín")

    result = check(BY_NAME, before, damage(make_rows(more=7)))

    assert result.verdict is Verdict.NOT_SURE
    (finding,) = result.findings
    assert (finding.kind, finding.is_sure) == (Kind.LETTERS, False)
    assert f'"{DAMAGED}", and it may be "Junín"' in finding.text
    before = damage(make_rows())
    result = check(BY_NAME, before, damage(make_rows(more=7)))
    assert result.verdict is Verdict.NOT_AFFECTED


def test_a_filter_that_does_not_find_the_damaged_name(check):
    code = (
        "import pandas as pd\n\n\n"
        "def transform(path):\n"
        "    df = pd.read_excel(path)\n"
        '    return df[df["Department"] == "Junín"]\n'
    )
    before = damage(make_rows(), "Junín")

    result = check(code, before, damage(make_rows(more=7)))

    assert result.verdict is Verdict.AFFECTED
    assert Kind.LETTERS in [finding.kind for finding in result.findings]


def test_damaged_letters_in_a_column_that_the_script_does_not_use(check):
    before, after = (
        [[*row, note if n else "Note"] for n, row in enumerate(make_rows(more=more))]
        for note, more in (("revisión", 0), ("revisi\u00c3\u00b3n", 7))
    )

    result = check(BY_NAME, before, after)

    assert result.verdict is Verdict.NOT_AFFECTED
    assert any("does not use that column" in text for text in result.harmless)


@pytest.mark.parametrize("how", [str, "{:,}.0".format, " {} ".format])
def test_figures_as_text_that_the_script_leaves_out(check, how):
    after = save_as_text(make_rows(more=2000), (2, 1), (5, 1), how=how)

    result = check(ONLY_NUMBERS, make_rows(), after)

    assert result.verdict is Verdict.AFFECTED
    (finding,) = result.findings
    assert finding.kind is Kind.TEXT
    assert 'In "Sales", 2 figures are saved as text (B3 and B6)' in finding.text


def test_figures_as_text_that_make_the_script_stop(check):
    code = BY_NAME.replace(
        '    df = df[["', '    df["Sales"] = df["Sales"] / 2\n    df = df[["'
    )

    after = save_as_text(make_rows(more=2000), (4, 1), how="{:,}".format)

    result = check(code, make_rows(), after)

    assert result.error.type == "TypeError"
    (finding,) = result.findings
    assert "1 figure is saved as text (B5)" in finding.text
    assert finding.lines


@pytest.mark.parametrize(
    "code",
    [
        BY_PLACE.replace("df.iloc[:, 1]", "pd.to_numeric(df.iloc[:, 1])"),
        BY_PLACE,
    ],
)
def test_figures_as_text_that_are_read_well(check, code):
    after = save_as_text(make_rows(more=7), (2, 1), (5, 1))

    result = check(code, make_rows(), after)

    assert result.verdict is Verdict.NOT_AFFECTED


def test_figures_as_text_next_to_a_code_that_has_to_be_text(check):
    code = ONLY_NUMBERS.replace("df[0]", 'df[0].map(lambda code: code + "-PE")')
    places = [str(number) for number in range(10, 18)]
    after = save_as_text(make_rows(places=places, more=7), (2, 1))

    result = check(code, make_rows(places=places), after)

    (finding,) = result.findings
    assert "1 figure is saved as text (B3)" in finding.text


def test_figures_as_text_that_do_not_matter(check):
    unused = check(
        ONLY_NUMBERS, make_rows(), save_as_text(make_rows(more=7), (2, 2), (5, 2))
    )
    already = check(
        ONLY_NUMBERS,
        save_as_text(make_rows(), (3, 1)),
        save_as_text(make_rows(more=7), (3, 1)),
    )

    assert unused.verdict is Verdict.NOT_AFFECTED
    assert already.verdict is Verdict.NOT_AFFECTED


@pytest.mark.parametrize(
    ("text", "figure"),
    [
        ("2074", 2074),
        (" -3.5 ", -3.5),
        (".5", 0.5),
        ("0", 0),
        ("2,074", 2074),
        ("1 234 567", 1234567),
        ("12,5", 12.5),
        ("0123", None),
        ("2023-24", None),
        ("n.d.", None),
        ("-", None),
        ("", None),
        ("5 (a)", None),
        (7, None),
    ],
)
def test_the_figure_of_a_text(text, figure):
    assert read_figure(text) == figure


def test_another_name_is_not_clear(check):
    header = ["Department of destination", "Sales", "Cost"]

    result = check(BY_NAME, make_rows(), make_rows(header, more=7))

    assert result.verdict is Verdict.AFFECTED
    assert not result.findings[0].is_clear


def test_a_script_written_for_both_names(check):
    header = ["Department of destination", "Sales", "Cost"]
    names = f"df.rename(columns={{'{header[0]}': 'Department'}})"
    code = BY_NAME.replace("    df = df[[", f"    df = {names}\n    df = df[[")

    result = check(code, make_rows(), make_rows(header, more=7))

    assert result.verdict is Verdict.NOT_AFFECTED
    assert any("the script has both names" in text for text in result.harmless)


@pytest.mark.parametrize(
    "code",
    [
        BY_PLACE.replace("(path)\n", "(path, header=1)\n").replace("sales", "Total"),
        BY_NAME.replace('sheet_name="Data"', "header=1").replace("Sales", "Total"),
    ],
)
def test_the_last_line_of_a_name_does_not_say_which_one_it_is(check, code):
    def make_report(top, more=0):
        header = ["Department", "Total", "Cost"]
        return [[None, top, "Other"], *make_rows(header, more=more)]

    result = check(
        code, make_report("Current dollars"), make_report("Constant dollars", more=7)
    )

    assert result.verdict is not Verdict.NOT_AFFECTED


def test_a_column_that_moved_only_affects_who_reads_by_place(check):
    before, after = make_rows(), move_sales(make_rows(more=7))

    by_name, by_place = (check(code, before, after) for code in (BY_NAME, BY_PLACE))

    assert by_name.verdict is Verdict.NOT_AFFECTED
    assert any('"Sales" moved from B to C' in text for text in by_name.harmless)
    assert by_place.verdict is Verdict.AFFECTED
    assert by_place.error is None
    finding = next(f for f in by_place.findings if f.kind is Kind.PLACE)
    assert 'the script now takes "Region"' in finding.text
    assert finding.is_clear


def test_a_change_in_what_it_does_not_use(check):
    after = make_rows(["Department", "Sales", "Total expenses"], more=7)

    result = check(BY_NAME, make_rows(), after)

    assert result.verdict is Verdict.NOT_AFFECTED
    assert result.harmless == [
        '"Cost" is now "Total expenses": the script does not use it.'
    ]


def test_a_column_that_is_gone(check):
    after = [[row[0], row[2]] for row in make_rows(more=7)]

    result = check(BY_NAME, make_rows(), after)

    assert result.verdict is Verdict.AFFECTED
    assert any(f.kind is Kind.GONE and f.lines == (7,) for f in result.findings)


def test_the_name_of_the_sheet(check):
    after = make_rows(more=7)

    by_name, by_place = (
        check(code, make_rows(), after, sheets=("Data", "Data 1"))
        for code in (BY_NAME, BY_PLACE)
    )

    assert by_name.verdict is Verdict.AFFECTED
    assert (by_name.findings[0].kind, by_name.findings[0].lines) == (Kind.SHEET, (6,))
    assert by_place.verdict is Verdict.NOT_AFFECTED


def test_the_unit(check):
    def add_unit(unit, rows):
        return [["Sales by department"], [f"In {unit} of dollars"], [], *rows]

    code = BY_PLACE.replace("(path)\n", "(path, header=3)\n")

    result = check(
        code,
        add_unit("thousands", make_rows()),
        add_unit("millions", make_rows(more=7)),
    )

    assert result.verdict is Verdict.AFFECTED
    assert [finding.kind for finding in result.findings] == [Kind.UNIT]


def test_one_more_row_above_the_header(check):
    code = BY_PLACE.replace("(path)\n", "(path, header=None, skiprows=2)\n")
    before = [["Sales of the year"], *make_rows()]
    after = [["Sales of the year"], ["By department"], *make_rows(more=7)]

    result = check(code, before, after)

    assert result.verdict is not Verdict.NOT_AFFECTED


def test_the_period_in_a_name(check):
    code = BY_NAME.replace("Sales", "Sales 2023")
    before = make_rows(["Department", "Sales 2023", "Cost"])
    after = make_rows(["Department", "Sales 2024", "Cost"], more=7)

    assert check(code, before, after).verdict is Verdict.AFFECTED
    assert check(BY_PLACE, before, after).verdict is Verdict.NOT_AFFECTED


def test_two_columns_that_change_places(check):
    code = (
        "import pandas as pd\n\n\n"
        "def transform(path):\n"
        "    df = pd.read_excel(path).iloc[:, [0, 1, 2]]\n"
        '    return df.set_axis(["department", "sales", "cost"], axis=1)\n'
    )
    before = make_rows(["Department", "Sales", "Cost"])
    after = make_rows(["Department", "Cost", "Sales"], more=7)

    result = check(code, before, after)

    assert result.verdict is Verdict.AFFECTED
    assert result.findings[0].kind is Kind.TABLE


def test_a_new_column_that_is_still_empty(check):
    code = (
        "import pandas as pd\n\n\n"
        "def transform(path):\n"
        "    return pd.read_excel(path)\n"
    )
    before = make_rows(["Department", "Sales", "Cost"])
    after = make_rows(["Department", "Sales", "Cost"], more=7)
    after[0] = [*after[0], "Tax"]

    result = check(code, before, after)

    assert result.verdict is Verdict.AFFECTED
    assert [finding.kind for finding in result.findings] == [Kind.TABLE]


def test_the_periods_that_move_to_other_columns(check):
    before = make_rows(["Department", "Sales 2022", "Sales 2023"])
    after = make_rows(["Department", "Sales 2023", "Sales 2024"], more=7)

    result = check(BY_PLACE, before, after)

    assert result.verdict is Verdict.NOT_SURE
    assert result.findings[0].kind is Kind.PERIOD


def test_the_months_of_another_year(check):
    def make_months(year, more=0):
        names = [f"Sales {year}-{month:02}-01" for month in (4, 8, 12)]
        return make_rows(["Department", *names], more=more)

    result = check(BY_PLACE, make_months(2023), make_months(2024, more=7))

    assert result.verdict is Verdict.NOT_AFFECTED


def test_a_date_that_it_uses(check):
    header = ["Department", "Day", "Sales"]
    before, after = (
        [
            header,
            *([p, date(year, 1, n + 1), n * 10 + year] for n, p in enumerate(PLACES)),
        ]
        for year in (2023, 2024)
    )
    after = [[row[0], row[2], row[1]] for row in after]
    code = """
import pandas as pd


def transform(path):
    df = pd.read_excel(path)
    return pd.DataFrame({"place": df.iloc[:, 0], "day": df.iloc[:, 1].astype(str)})
"""

    assert check(code, before, before).verdict is Verdict.NOT_AFFECTED
    assert check(code, before, after).verdict is Verdict.AFFECTED


@pytest.mark.parametrize(
    "reading",
    [
        'pd.read_excel(path, usecols="A:B")',
        "pd.read_excel(path, usecols=[0, 1], dtype={0: str})",
        "pd.ExcelFile(path).parse(0)",
        'pd.read_excel(open(path, "rb"))',
        'pd.read_excel(path, sheet_name=None)["Data"]',
        'pd.read_excel(path, engine="openpyxl", nrows=100)',
    ],
)
def test_other_ways_to_read(check, reading):
    code = BY_PLACE.replace("pd.read_excel(path)", reading)
    before = make_rows()

    assert check(code, before, make_rows(more=7)).verdict is Verdict.NOT_AFFECTED
    moved = move_sales(make_rows(more=7))
    assert check(code, before, moved).verdict is Verdict.AFFECTED


@pytest.mark.parametrize(
    "use",
    [
        "df[df.iloc[:, 1].notna()]",
        "df[df.iloc[:, 1] > 0]",
        "df.sort_values(df.columns[1])",
        "df.nlargest(3, df.columns[1])",
        "df.drop_duplicates(subset=[df.columns[1]])",
        "df[~df.iloc[:, 1].duplicated()]",
    ],
)
def test_a_column_that_is_used_and_is_not_in_the_table(check, use):
    code = f"""
import pandas as pd


def transform(path):
    df = pd.read_excel(path)
    df = {use}
    return pd.DataFrame({{"place": list(df["Department"])}})
"""
    before = make_rows()
    after = [
        [row[0], "Other" if not n else 100 - n, *row[1:]]
        for n, row in enumerate(make_rows(more=7))
    ]

    assert check(code, before, make_rows(more=7)).verdict is Verdict.NOT_AFFECTED
    assert check(code, before, after).verdict is Verdict.AFFECTED


def test_a_script_with_another_file_and_the_year_of_the_name(check, tmp_path):
    (tmp_path / "helper_of_test.py").write_text("SHEET = 'Data'\n")
    code = """
from pathlib import Path

import pandas as pd
from helper_of_test import SHEET


def transform(path):
    print("this does not break the answer")
    df = pd.read_excel(path, sheet_name=SHEET)
    df["year"] = int(Path(path).stem)
    return df[["Department", "Sales", "year"]]
"""

    result = check(code, make_rows(), make_rows(more=7))

    assert result.verdict is Verdict.NOT_AFFECTED, result


@pytest.mark.parametrize(
    ("body", "problem"),
    [
        (
            "return pd.read_excel(path)['Other']",
            "does not work with the file of before",
        ),
        ("return 5", "returned int"),
        (
            "import random; df = pd.read_excel(path); df['x'] = random.random();"
            " return df",
            "another table each time",
        ),
        ("return pd.DataFrame({'a': [1]})", "did not read the file with pandas"),
        ("pd.read_excel(path); return pd.DataFrame({'a': [1]})", "is the same with"),
        (
            "import openpyxl; s = openpyxl.load_workbook(path).active;"
            " return pd.DataFrame(list(s.values))",
            "did not read the file with pandas",
        ),
        ("import os; os._exit(3)", "ended all the program"),
    ],
)
def test_what_cannot_be_checked_is_not_sure(check, body, problem):
    code = f"import pandas as pd\n\n\ndef transform(path):\n    {body}\n"

    result = check(code, make_rows(), make_rows(more=7))

    assert result.verdict is Verdict.NOT_SURE
    assert problem in result.problem


@pytest.mark.parametrize("code", ["def transform(:", "x = 1", "import nothing_like_it"])
def test_a_script_that_cannot_start(check, code):
    result = check(code, make_rows(), make_rows())

    assert result.verdict is Verdict.NOT_SURE
    assert result.problem
    if "nothing_like_it" in code:
        assert sys.executable in result.problem


def test_it_changes_and_saves_nothing(check, tmp_path):
    check(BY_NAME, make_rows(), make_rows(more=7))
    before = {path: path.read_bytes() for path in tmp_path.iterdir()}

    result = check_script(*(tmp_path / n for n in ("transform.py", *_FILES)))

    assert result.runs > 5
    assert {path: path.read_bytes() for path in tmp_path.iterdir()} == before


_FILES = "2023.xlsx", "2024.xlsx"


def test_the_command(check, tmp_path):
    check(BY_NAME, make_rows(), make_rows(["Dept.", "Sales", "Cost"], more=7))
    script, before, after = (str(tmp_path / name) for name in ("transform.py", *_FILES))
    command = ["check", script, "--before", before, "--after"]

    broken = CliRunner().invoke(app, [*command, after, "--ai"])
    same = CliRunner().invoke(app, [*command, before, "--json"])
    people = CliRunner().invoke(app, [*command, after])

    assert broken.exit_code == people.exit_code == 1
    assert "it stops" in broken.output and "Lines 7 and 8" in broken.output
    assert same.exit_code == 0
    assert json.loads(same.output)["verdict"] == "not affected"
    assert "transform.py, lines 7 and 8" in people.output


def test_the_time_has_a_limit(tmp_path):
    script = tmp_path / "transform.py"
    script.write_text("def transform(path):\n    while True: pass\n")
    file = tmp_path / "2023.xlsx"
    write(file, make_rows())

    result = check_script(script, file, file, timeout=1)

    assert result.verdict is Verdict.NOT_SURE
    assert "stopped after 1 seconds" in result.problem


def test_the_lines_of_a_script():
    usage = read_usage('"""Sales"""\nx = df["Sales"]\ny = df.iloc[:, 3]\nz = "A:F"\n')

    assert usage.texts["Sales"] == {2}
    assert usage.numbers[3] == {3}


def test_pandas_is_not_needed_to_start():
    code = "import sys, driftmend.cli; print('pandas' in sys.modules)"

    output = subprocess.run(
        [sys.executable, "-c", code], capture_output=True, text=True, check=True
    )
    assert output.stdout.strip() == "False"


def test_codes_are_not_figures_saved_as_text(check):
    codes = ["31-33", "3111,7,8", "3112,5", "3113,4", 3121, 3122, 3131, 3132]
    spaced = [c.replace(",", ", ") if isinstance(c, str) else c for c in codes]
    before = make_rows(places=spaced)
    after = make_rows(places=codes, more=7)

    result = check(BY_PLACE, before, after)

    assert not [f for f in result.findings if f.kind is Kind.TEXT]


BY_NUMBER = """
import pandas as pd


def transform(path):
    df = pd.read_excel(path)
    sales = df["Sales"].astype(str).str.replace(",", "")
    return pd.DataFrame({"sales": pd.to_numeric(sales, errors="coerce")})
"""


def write_figure(comma, scale=1):
    def write_one(value):
        text = f"{value * scale + 1234.56:,.2f}"
        return text.translate(str.maketrans(",.", ".,")) if comma else text

    return write_one


def as_text(how, more=0):
    return save_as_text(
        make_rows(more=more), *((row, 1) for row in range(1, 9)), how=how
    )


@pytest.mark.parametrize("before", [make_rows(), as_text(write_figure(comma=False))])
def test_the_decimal_mark_is_another_one(check, before):
    after = as_text(write_figure(comma=True), more=7)

    result = check(BY_NUMBER, before, after)

    assert result.verdict is Verdict.AFFECTED
    [finding] = [f for f in result.findings if f.kind is Kind.TEXT]
    assert 'Their decimal mark is the comma, as in "1.261,56".' in finding.text


def test_the_script_reads_well_the_decimal_mark(check):
    after = as_text(write_figure(comma=False), more=7)

    result = check(BY_NUMBER, make_rows(), after)

    assert result.verdict is Verdict.NOT_AFFECTED


@pytest.mark.parametrize("figure", ["1.{:03}", "1,{:03}"])
def test_a_figure_that_can_be_read_in_two_ways_is_a_doubt(check, figure):
    after = as_text(figure.format)

    result = check(BY_NUMBER, make_rows(), after)

    assert result.verdict is Verdict.NOT_SURE
    [finding] = result.findings
    assert "It cannot be known if it is 1020 or 1.02" in finding.text


def test_it_is_not_a_doubt_if_the_file_before_was_so_too(check):
    result = check(BY_NUMBER, as_text("1,{:03}".format), as_text("2,{:03}".format))

    assert result.verdict is Verdict.NOT_AFFECTED


@pytest.mark.parametrize(
    ("before", "after", "verdict"),
    [
        (write_figure(comma=False), "1.{:03}", Verdict.NOT_SURE),
        ("1,{:03}", "1.{:03}", Verdict.NOT_SURE),
        (write_figure(comma=False), "1,{:03}", Verdict.NOT_AFFECTED),
    ],
)
def test_the_file_before_helps_to_know_the_mark(check, before, after, verdict):
    before = before.format if isinstance(before, str) else before

    result = check(BY_NUMBER, as_text(before), as_text(after.format))

    assert result.verdict is verdict


@pytest.mark.parametrize(
    ("texts", "mark"),
    [
        (["1.234", "1.234,5"], COMMA),
        (["1.234", "0.5"], PERIOD),
        (["1.234.567"], COMMA),
        (["1 234,56"], COMMA),
        (["1,234", "2.345"], UNKNOWN + ",."),
        (["1.234", "87"], UNKNOWN + "."),
        (["1234", "7"], None),
        (["1.234,56", "1,234.56"], PERIOD),
    ],
)
def test_all_the_column_says_its_decimal_mark(texts, mark):
    assert find_mark(texts) == mark


@pytest.mark.parametrize(
    ("text", "mark", "figure"),
    [
        ("1.234", COMMA, 1234),
        ("1.234", PERIOD, 1.234),
        ("1.234,56", PERIOD, 1234.56),
        ("-1'234.50", PERIOD, -1234.5),
        ("007", COMMA, None),
        ("31.12.2023", COMMA, None),
    ],
)
def test_a_figure_with_each_decimal_mark(text, mark, figure):
    assert read_figure(text, mark) == figure
