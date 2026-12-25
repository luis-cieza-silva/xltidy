import csv
from datetime import date, datetime, time, timedelta

import openpyxl
import pytest
from typer.testing import CliRunner

from xltidy import cli
from xltidy import save as save_module
from xltidy.cli import app
from xltidy.read import read_book
from xltidy.recipe import Discard, Result, Table, Value
from xltidy.report import Report
from xltidy.save import SUMMARY_NAME, Format, SaveError, save

from .test_program import RECIPE


def table(*values, name="data", column="value"):
    """Return a table with these values and a number, so no row is repeated."""
    return Table(
        name,
        [
            {"n": Value(n, "S!A1"), column: Value(value, "S!A1")}
            for n, value in enumerate(values)
        ],
    )


@pytest.fixture
def save_tables(tmp_path):
    def _save(*tables, report=None, discarded=(), **options):
        result = Result(list(tables), list(discarded))
        return save(tmp_path / "report.xls", result, report or Report(), **options)

    return _save


def read_values(path):
    sheet = read_book(path).sheets[0]
    last = sheet.used_range.last_row
    cells = (sheet.cells.get((row, 2)) for row in range(2, last + 1))
    return [cell and cell.value for cell in cells]


VALUES = [
    None,
    "Lima",
    "001",
    "2024-01-01",
    "=1+1",
    "+1",
    "#N/A",
    " spaces ",
    "two\nlines",
    "a\r\nb",
    "bell\x07",
    "_x000D_",
    "😀 ñ",
    "x" * 32_767,
    True,
    False,
    0,
    -7,
    570041,
    0.30000000000000004,
    0.834512345678901,
    -1.5e-300,
    1e300,
    12345678901234568,
    datetime(2024, 1, 2, 3, 4, 5),
    time(3, 4, 5),
    timedelta(days=2, hours=3),
]


def test_excel_keeps_every_value(save_tables):
    [path] = save_tables(table(*VALUES))

    saved = read_values(path)

    assert path.name == "report_tidy.xlsx"
    assert saved == VALUES
    # 1 and True are equal in Python.
    numbers = (int, float)
    for value, original in zip(saved, VALUES, strict=True):
        assert type(value) is type(original) or type(value) in numbers


@pytest.mark.parametrize(
    "day", [date(1900, 1, 1), date(1900, 2, 28), date(1900, 3, 1), date(2024, 12, 31)]
)
def test_excel_keeps_dates(save_tables, day):
    [path] = save_tables(table(day))

    # Excel has no dates without a time.
    assert read_values(path) == [datetime.combine(day, time())]


def test_csv_keeps_every_value(save_tables):
    [path] = save_tables(
        table(
            None, "001", "=1+1", 'a "b", c', "two\nlines", "a\r\nb", "ñ", True,
            0.1 + 0.2, 10**30, date(1850, 1, 2), datetime(2024, 1, 2, 3, 4, 5),
            time(3, 4), timedelta(days=1, hours=3),
            timedelta(seconds=-90, microseconds=-5),
        ),
        format=Format.CSV,
    )  # fmt: skip

    with path.open(encoding="utf-8", newline="") as file:
        rows = list(csv.reader(file))

    assert path.name == "report_data.csv"
    assert rows[0] == ["n", "value"]
    assert [value for _, value in rows[1:]] == [
        "", "001", "=1+1", 'a "b", c', "two\nlines", "a\r\nb", "ñ", "true",
        "0.30000000000000004", str(10**30), "1850-01-02", "2024-01-02T03:04:05",
        "03:04:00", "27:00:00", "-00:01:30.000005",
    ]  # fmt: skip


@pytest.mark.parametrize(
    ("value", "message"),
    [
        ("x" * 32_768, "32,768 characters"),
        ("😀" * 16_384, "a cell can have"),
        (2**53 + 1, "too many digits"),
        (10**400, "too many digits"),
        (date(1899, 12, 31), "starts in 1900"),
        (datetime(1850, 1, 1), "starts in 1900"),
        ("\ud800", "cannot save"),
    ],
)
def test_excel_stops_before_changing_a_value(tmp_path, save_tables, value, message):
    with pytest.raises(SaveError, match=message) as error:
        save_tables(table(value))

    assert "--format csv" in str(error.value)
    assert list(tmp_path.iterdir()) == []


def test_excel_limits_of_rows_and_columns(monkeypatch, save_tables):
    monkeypatch.setattr(save_module, "_MAX_ROWS", 3)
    save_tables(table(1, 2))
    with pytest.raises(SaveError, match="3 rows .* --format csv"):
        save_tables(table(1, 2, 3))

    monkeypatch.setattr(save_module, "_MAX_COLUMNS", 1)
    with pytest.raises(SaveError, match="2 columns .* --format csv"):
        save_tables(table(1))


@pytest.mark.parametrize(
    "name", ["x" * 32, "a/b", "a:b", "[a]", "'a", "a'", "History", "a\x07", "\ud800"]
)
def test_names_that_a_sheet_cannot_have(tmp_path, save_tables, name):
    with pytest.raises(SaveError, match="name of an Excel sheet"):
        save_tables(table(1, name=name))

    assert list(tmp_path.iterdir()) == []


@pytest.mark.parametrize("name", ["../../x", "/x", "a\\b", "C:x", "a\x00", "\ud800"])
def test_a_table_cannot_choose_another_folder(tmp_path, save_tables, name):
    with pytest.raises(SaveError, match="name of a file"):
        save_tables(table(1, name=name), format=Format.CSV)

    assert list(tmp_path.iterdir()) == []


def test_the_header_is_text(save_tables):
    [path] = save_tables(table(1, column="=1+1"))

    assert read_book(path).sheets[0].cells[1, 2].value == "=1+1"


def read_summary(path):
    sheet = read_book(path).sheets[-1]
    return sheet.name, [cell.value for cell in sheet.cells.values()]


def test_the_summary_is_the_last_sheet(save_tables):
    report = Report()
    report.warn("Check the unit.", "Table 'a', row 1")
    report.checks["Every value is right"] = "Passed: 6 values"
    [path] = save_tables(
        table(1, name="a"),
        table(1, 2, name="b"),
        report=report,
        discarded=[Discard("S", "A1:B2", "=note")],
    )

    assert [sheet.name for sheet in read_book(path).sheets] == ["a", "b", SUMMARY_NAME]
    _, content = read_summary(path)
    for expected in (
        "report.xls",
        "Passed: 6 values",
        "Check the unit.",
        "A1:B2",
        "=note",
        save_module.PROJECT_URL,
    ):
        assert expected in content
    assert not any(str(path.parent) in str(value) for value in content)


def test_without_summary(save_tables):
    [path] = save_tables(table(1), with_summary=False)

    assert openpyxl.load_workbook(path).sheetnames == ["data"]


def test_a_table_with_the_name_of_the_summary(save_tables):
    [path] = save_tables(table(1, name=SUMMARY_NAME.upper()))

    assert openpyxl.load_workbook(path).sheetnames == [
        SUMMARY_NAME.upper(),
        f"{SUMMARY_NAME} 2",
    ]


def test_long_or_strange_texts_do_not_break_the_summary(save_tables):
    discarded = [Discard("S", "A1", "\ud800" + "x" * 40_000)] * 1_001

    [path] = save_tables(table(1), discarded=discarded)

    assert "... 1 more" in read_summary(path)[1]


@pytest.mark.parametrize("format", Format)
def test_existing_files_are_kept(tmp_path, save_tables, format):
    [path] = save_tables(table(1), format=format)
    before = path.read_bytes()

    with pytest.raises(SaveError, match="already exists. Use --overwrite"):
        save_tables(table(2), format=format)
    assert path.read_bytes() == before

    save_tables(table(2, 3), format=format, overwrite=True)
    assert path.read_bytes() != before
    assert list(tmp_path.iterdir()) == [path]


def test_one_existing_csv_stops_all(tmp_path, save_tables):
    save_tables(table(1, name="b"), format=Format.CSV)

    with pytest.raises(SaveError, match="report_b.csv already exists"):
        save_tables(table(1, name="a"), table(1, name="b"), format=Format.CSV)

    assert [path.name for path in tmp_path.iterdir()] == ["report_b.csv"]


def test_tables_that_failed_are_never_saved(tmp_path, save_tables):
    report = Report()
    report.fail("Wrong.", "row 1")

    with pytest.raises(SaveError):
        save_tables(table(1), report=report)

    assert list(tmp_path.iterdir()) == []


def test_a_folder_that_does_not_exist(tmp_path):
    result = Result([table(1)])

    with pytest.raises(SaveError, match="cannot be saved"):
        save(tmp_path / "missing" / "report.xls", result, Report())


# The command.


@pytest.fixture
def run_convert(tmp_path, xlsx_file):
    def _run(code=RECIPE, *options):
        recipe = tmp_path / "recipe.py"
        recipe.write_text(code)
        command = ["convert", str(xlsx_file), "--recipe", str(recipe), "--ai", *options]
        return CliRunner().invoke(app, command)

    return _run


def test_convert_works_without_docker(monkeypatch, tmp_path, run_convert):
    monkeypatch.setenv("PATH", "")

    result = run_convert()

    saved = tmp_path / "report_tidy.xlsx"
    assert result.exit_code == 0, result.stderr
    assert f"Saved: {saved}" in result.stdout
    assert read_book(saved).sheets[0].name == "data"


def test_convert_saves_nothing_if_a_value_is_wrong(tmp_path, run_convert):
    code = RECIPE.replace("Value(cell.text, cell)", "Value('Lima', cell)")

    result = run_convert(code)

    assert result.exit_code == 1
    assert "Nothing was saved" in result.stdout
    assert not list(tmp_path.glob("*tidy*"))


def test_convert_refuses_before_running_the_recipe(monkeypatch, tmp_path, run_convert):
    (tmp_path / "report_tidy.xlsx").write_text("mine")
    monkeypatch.setattr(cli, "run_recipe", lambda *args, **kwargs: pytest.fail())

    result = run_convert()

    assert result.exit_code == 1
    assert "already exists" in result.stderr
    assert (tmp_path / "report_tidy.xlsx").read_text() == "mine"


def test_a_long_name_fails_before_saving_and_can_be_a_csv(tmp_path, run_convert):
    name = "sales_of_every_region_and_every_store"
    code = RECIPE.replace('Table("data"', f'Table("{name}"')
    assert name in code

    result = run_convert(code)
    assert result.exit_code == 1
    assert f"'{name}': it has 37 characters, and the limit is 31" in result.stdout
    assert not list(tmp_path.glob("*tidy*"))

    assert run_convert(code, "--format", "csv").exit_code == 0
    assert (tmp_path / f"report_{name}.csv").exists()


def test_convert_options(tmp_path, run_convert):
    assert run_convert(RECIPE, "--format", "csv").exit_code == 0
    assert (tmp_path / "report_data.csv").read_text().startswith("text,file\n")

    run_convert()
    assert run_convert(RECIPE, "--no-summary", "--overwrite").exit_code == 0
    path = tmp_path / "report_tidy.xlsx"
    assert openpyxl.load_workbook(path).sheetnames == ["data"]


def test_check_says_that_it_does_not_save(tmp_path, xlsx_file):
    recipe = tmp_path / "recipe.py"
    recipe.write_text(RECIPE)

    result = CliRunner().invoke(
        app, ["check", str(xlsx_file), "--recipe", str(recipe), "--ai"]
    )

    assert "Nothing was saved: use xltidy convert to save it." in result.stdout
    assert sorted(tmp_path.iterdir()) == sorted([recipe, xlsx_file])


def test_check_finds_a_name_that_convert_cannot_save(tmp_path, xlsx_file):
    recipe = tmp_path / "recipe.py"
    recipe.write_text(RECIPE.replace('Table("data"', f'Table("{"x" * 32}"'))

    result = CliRunner().invoke(
        app, ["check", str(xlsx_file), "--recipe", str(recipe), "--ai"]
    )

    assert result.exit_code == 1
    assert "The table cannot be saved in Excel with this name." in result.stdout
