import subprocess
import sys
from datetime import date

import pandas as pd
import pytest

import driftmend
from driftmend.function import FunctionError, read_function

from .scripts import BY_NAME, make_rows, write

TAX = 2
COLUMNS = ["Department", "Sales"]
TODAY = date(2024, 1, 1)


def add_tax(df):
    return df.assign(Sales=df["Sales"] * TAX)


def clean(path: str) -> pd.DataFrame:
    df = pd.read_excel(path)
    return add_tax(df[COLUMNS])


def clean_both(path):
    df = pd.read_excel(path)
    df = df.rename(columns={"Departments": "Department"})
    return df[["Department", "Sales"]]


def use_date(path):
    return pd.read_excel(path).assign(day=TODAY)


@pytest.fixture
def report(tmp_path):
    write(tmp_path / "2022.xlsx", make_rows())
    header = ["Departments", "Sales", "Cost"]
    write(tmp_path / "2023.xlsx", make_rows(header, more=7))
    return tmp_path


def run(folder, function, year, **options):
    return driftmend.run(
        function,
        file=str(folder / f"{year}.xlsx"),
        out=str(folder / "table.csv"),
        state=folder / "state",
        **options,
    )


def say(result):
    return " ".join(str(result).split())


def test_a_function_with_any_name_and_what_it_uses(report):
    result = run(report, clean, 2022)

    assert result.ok
    assert list(result.table.columns) == COLUMNS
    assert result.table["Sales"][0] == 40
    assert "table.csv was created: 8 rows of 2022.xlsx" in say(result)
    assert repr(result) == str(result)

    stopped = run(report, clean, 2023)

    assert not stopped.ok
    text = say(stopped)
    assert "table.csv was not updated: in 2023.xlsx, " in text
    assert 'the column "Department" is now called "Departments".' in text
    line = clean.__code__.co_firstlineno + 2
    assert f"test_api.py, line {line}" in text
    assert 'df = df.rename(columns={"Departments": "Department"})' in text
    assert "drm " not in text and "the script" not in text
    with pytest.raises(ValueError, match="no table to use"):
        _ = stopped.table


def test_the_line_that_it_recommends_reads_both_files(report):
    assert run(report, clean_both, 2022).ok
    result = run(report, clean_both, 2023)
    assert result.ok, result
    assert result.table["Sales"][0] == 27


def test_a_table_that_was_stopped_can_be_accepted(report):
    def take(path):
        return pd.read_excel(path).iloc[:, [0, 1]]

    assert run(report, take, 2022).ok
    stopped = run(report, take, 2023)
    assert not stopped.ok
    assert ".accept()" in say(stopped)

    accepted = stopped.accept()

    assert accepted.ok
    assert "table.csv was updated: 8 rows of 2023.xlsx" in say(accepted)
    assert list(accepted.table.columns) == ["Departments", "Sales"]


def test_an_accepted_table_can_be_a_new_one(report):
    def take(path):
        return pd.read_excel(path).iloc[:, [0, 1]]

    assert run(report, take, 2022).ok
    (report / "table.csv").unlink()

    accepted = run(report, take, 2023).accept()

    assert "table.csv was created: 8 rows of 2023.xlsx" in say(accepted)


def test_the_table_keeps_the_types_of_the_function(report):
    def make_codes(path):
        df = pd.read_excel(path)
        return pd.DataFrame({"code": ["001"] * len(df), "sales": df["Sales"]})

    assert run(report, make_codes, 2022).table["code"][0] == "001"


def test_a_table_that_is_not_the_one_that_was_checked_is_an_error(report):
    result = run(report, clean, 2022)
    (report / "table.csv").write_text("other\n1\n")
    with pytest.raises(ValueError, match="not the one that was checked"):
        _ = result.table


def test_a_script_can_be_repaired(report):
    script = report / "transform.py"
    script.write_text(BY_NAME.replace(', sheet_name="Data"', ""))

    assert run(report, script, 2022).ok
    result = run(report, str(script), 2023, fix=True)

    assert result.ok, result
    assert list(result.table.columns) == ["Department", "Sales"]
    assert run(report, script, 2022).table["Sales"][0] == 20


def test_what_cannot_be_used_says_why(report):
    connection = object()
    later = None

    def use_connection(path):
        return pd.read_excel(path, storage_options=connection)

    def use_later(path):
        return not_defined(path)  # noqa: F821

    with pytest.raises(FunctionError, match="uses connection, which is outside"):
        run(report, use_connection, 2022)
    with pytest.raises(FunctionError, match="uses not_defined, which does not exist"):
        run(report, use_later, 2022)
    with pytest.raises(FunctionError, match="uses TODAY"):
        run(report, use_date, 2022)
    with pytest.raises(FunctionError, match="made with def"):
        run(report, lambda path: later, 2022)
    with pytest.raises(FunctionError, match="fix only repairs a .py file"):
        run(report, clean, 2022, fix=True)
    with pytest.raises(FunctionError, match="give the function itself"):
        run(report, "notebook.ipynb", 2022)
    assert not (report / "table.csv").exists()


def test_a_column_with_the_name_of_a_variable_is_not_taken_as_it():
    def clean(path):
        TODAY = 1
        return pd.read_excel(path).TODAY + TODAY

    assert "TODAY =" not in read_function(clean).text.split("def clean")[0]


PROGRAM = """
import pandas as pd
from helpers import double
import driftmend as drm

NAME = "Sales"

def clean(path):
    df = pd.read_excel(path)
    return double(df[["Department", NAME]])

if __name__ == "__main__":
    result = drm.run(clean, file="2022.xlsx", out="table.csv")
    print(result.ok, result.table[NAME][0])
    print(drm.run(clean, file="2023.xlsx", out="table.csv"))
"""


def test_a_program_that_runs_on_its_own(report):
    (report / "etl.py").write_text(PROGRAM)
    (report / "helpers.py").write_text("def double(df):\n    return df\n")

    done = subprocess.run(
        [sys.executable, "etl.py"], cwd=report, capture_output=True, text=True
    )

    assert "True 20" in done.stdout, done.stderr
    assert "etl.py, line 10" in done.stdout
    assert (report / ".driftmend" / "functions" / "clean.py").is_dir()


def test_a_transform_that_is_imported_is_used_as_its_script(report, monkeypatch):
    (report / "own_script.py").write_text(BY_NAME.replace(', sheet_name="Data"', ""))
    monkeypatch.syspath_prepend(report)
    import own_script

    assert run(report, own_script.transform, 2022).ok
    assert run(report, own_script.transform, 2023, fix=True).ok
    assert (report / "own_script_forms.py").exists()


def test_without_out_the_table_is_only_given(report):
    def clean(path):
        return pd.read_excel(path)[["Department", "Sales"]]

    def call(year):
        file = str(report / f"{year}.xlsx")
        return driftmend.run(clean, file=file, state=report / "state")

    first = call(2022)

    assert first.ok and len(first.table) == 8
    assert say(first).startswith("The table was created: 8 rows of 2022.xlsx")
    assert "Review result.table" in say(first)
    stopped = call(2023)
    assert not stopped.ok
    assert say(stopped).startswith("The table was not created: in 2023.xlsx, ")
    with pytest.raises(ValueError, match="There is no table to use"):
        _ = stopped.table
    assert not list(report.glob("*.csv"))


def test_without_out_another_table_is_an_error(report):
    file = report / "2022.xlsx"
    result = driftmend.run(clean, file=file, state=report / "state")
    write(file, make_rows(COLUMNS)[:-1])

    with pytest.raises(ValueError, match="not the one that was checked"):
        _ = result.table


def test_without_out_a_script_can_be_repaired(report):
    script = report / "own.py"
    script.write_text(
        "import pandas as pd\n\n\ndef transform(path):\n"
        '    return pd.read_excel(path)[["Department", "Sales"]]\n'
    )
    assert driftmend.run(script, file=report / "2022.xlsx").ok

    fixed = driftmend.run(script, file=report / "2023.xlsx", fix=True)

    assert "Script repaired, and the table was created: 8 rows" in say(fixed)
    assert len(fixed.table) == 8
    assert not list(report.glob("*.csv"))


def test_without_out_a_table_can_be_accepted(report):
    def take(path):
        return pd.read_excel(path).iloc[:, [0, 1]]

    for year in (2022, 2023):
        file = str(report / f"{year}.xlsx")
        result = driftmend.run(take, file=file, state=report / "state")

    accepted = result.accept()

    assert accepted.ok and len(accepted.table) == 8
    assert "Accepted, and the table was created: 8 rows" in say(accepted)
    assert not list(report.glob("*.csv"))
