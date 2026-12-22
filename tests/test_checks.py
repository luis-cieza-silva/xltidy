import pytest

from xltidy.checks import check_names
from xltidy.recipe import Result, Table, Value


def check(table, column):
    return check_names(Result([Table(table, [{column: Value(1, "S!A1")}])]))


@pytest.mark.parametrize("name", ["exportaciones", "valor_fob_usd", "t2", "地区"])
def test_good_names(name):
    assert not check(name, name).warnings


@pytest.mark.parametrize(
    ("name", "better"),
    [
        ("Exports", "exports"),
        ("Año fiscal", "anio_fiscal"),
        ("Niños", "ninos"),
        ("valor (US$)", "valor_us"),
        ("región", "region"),
        ("a\x1b[2J", "a_2j"),
    ],
)
def test_names_that_are_hard_to_use(name, better):
    report = check("data", name)

    assert report.passed
    [finding] = report.warnings.values()
    assert finding.count == 1
    assert finding.examples[0].endswith(f": {better} is better")
    assert "\x1b" not in report.render()


def test_the_name_of_the_table_is_checked_too():
    assert "Table 'My Table': my_table is better" in check("My Table", "a").render()
