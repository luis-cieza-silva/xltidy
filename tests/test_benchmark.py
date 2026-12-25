from datetime import date

import pytest
import xlsxwriter
from typer.testing import CliRunner

from benchmark.__main__ import app, render
from benchmark.compare import Outcome, compare
from benchmark.expected import Expected, ExpectedError
from tests.test_origin_check import make_book
from xltidy.origin_check import check_origins
from xltidy.recipe import Result, Table, Value

# Two regions, two years, and the same header again on another page.
BOOK = make_book(
    {
        "A1": "Thousands of soles",
        "B2": 2023,
        "C2": 2024,
        "A3": "Lima",
        "B3": 10,
        "C3": 20,
        "A4": "Cusco",
        "B4": 30,
        "C4": 40,
        "A5": "Total",
        "B5": 40,
        "C5": 60,
        "B9": 2023,
    }
)
REGIONS = {3: "Lima", 4: "Cusco"}
YEARS = {"B": 2023, "C": 2024}


def cell(value, *coordinates):
    return Value(value, [f"Data!{c}" for c in coordinates])


def make_rows():
    return [
        {
            "region": cell(name, f"A{row}"),
            "year": cell(year, f"{letter}2"),
            "unit": cell("Thousands of soles", "A1"),
            "value": cell(
                BOOK.sheets[0].cells[row, ord(letter) - 64].value, letter + str(row)
            ),
        }
        for row, name in REGIONS.items()
        for letter, year in YEARS.items()
    ]


def expect(rows, figure="value", units=None, book=BOOK):
    result = Result([Table("gdp", rows)])
    assert check_origins(book, result).passed
    return Expected("", result, {"gdp": figure}, units or {})


def run(rows, expected=None, book=BOOK, name="gdp"):
    return compare(book, expected or expect(make_rows()), Result([Table(name, rows)]))


def count(comparison):
    return {o: f.count for o, f in comparison.outcomes.items() if f.count}


def test_a_result_is_equal_to_itself():
    comparison = run(make_rows())
    assert count(comparison) == {Outcome.RIGHT: 4}
    assert comparison.score == 100
    assert not (comparison.reviews or comparison.labels or comparison.extra)


def test_names_and_order_do_not_matter():
    rows = [
        {
            "amount": r["value"],
            "measure": r["unit"],
            "y": r["year"],
            "place": r["region"],
        }
        for r in reversed(make_rows())
    ]
    comparison = run(rows, name="other")
    assert comparison.score == 100
    assert "gdp.region: 'other.place'" in render(comparison)
    assert "another name" not in render(run(make_rows()))


def test_tables_can_be_split():
    rows = make_rows()
    result = Result([Table("lima", rows[:2]), Table("cusco", rows[2:])])
    assert compare(BOOK, expect(rows), result).score == 100


def test_swapped_labels_pass_the_check_and_lose_points():
    rows = make_rows()
    rows[0]["region"], rows[2]["region"] = rows[2]["region"], rows[0]["region"]
    assert check_origins(BOOK, Result([Table("gdp", rows)])).passed
    comparison = run(rows)
    assert count(comparison) == {Outcome.RIGHT: 2, Outcome.WRONG_LABEL: 2}
    assert comparison.score == 50
    [first, _] = comparison.outcomes[Outcome.WRONG_LABEL].examples
    assert "region is 'Lima', and the result has 'Cusco'" in first
    assert comparison.labels["gdp.region"] == {Outcome.WRONG_LABEL: 2}


def test_a_label_can_come_from_a_repeated_header():
    rows = make_rows()
    rows[0]["year"] = cell(2023, "B9")
    assert run(rows).score == 100


def test_a_missing_label():
    rows = make_rows()
    for row in rows:
        del row["region"]
    comparison = run(rows)
    assert count(comparison) == {Outcome.MISSING_LABEL: 4}
    assert comparison.score == 0


def test_a_label_that_may_be_in_a_name_goes_to_review():
    rows = [{**r, "thousands_of_soles": r["value"]} for r in make_rows()]
    for row in rows:
        del row["unit"], row["value"]
    comparison = run(rows)
    assert count(comparison) == {Outcome.REVIEW: 4}
    [(text, times)] = comparison.reviews.items()
    assert "gdp.thousands_of_soles" in text and times == 4


def test_a_wide_table_goes_to_review():
    rows = [
        {
            "region": one["region"],
            "unit": one["unit"],
            "2023": one["value"],
            "2024": two["value"],
        }
        for one, two in (make_rows()[:2], make_rows()[2:])
    ]
    comparison = run(rows)
    assert count(comparison) == {Outcome.REVIEW: 4}
    assert any(
        "year 2023" in text and "gdp.2023" in text for text in comparison.reviews
    )


def test_a_label_written_in_another_way_goes_to_review():
    rows = make_rows()
    for row in rows:
        row["unit"] = cell("Thousands", "A1")
    comparison = run(rows)
    assert count(comparison) == {Outcome.REVIEW: 4}
    assert list(comparison.reviews) == [
        "unit 'Thousands of soles' is written as 'Thousands'."
    ]


MONTHS = make_book({"A1": 2024, "B1": "Mar", "C1": "Apr P/", "B2": 10, "C2": 20})


@pytest.mark.parametrize(
    ("april", "outcome"),
    [
        # The row has the mark, but not in its own column.
        ("Apr P/", Outcome.REVIEW),
        ("Apr", Outcome.MISSING_LABEL),
    ],
)
def test_a_mark_that_stays_in_another_label_goes_to_review(april, outcome):
    expected = [
        {
            "date": cell(date(2024, 3, 1), "B1", "A1"),
            "mark": cell(None, "A2"),
            "value": cell(10, "B2"),
        },
        {
            "date": cell(date(2024, 4, 1), "C1", "A1"),
            "mark": cell("P/", "C1"),
            "value": cell(20, "C2"),
        },
    ]
    rows = [
        {"m": cell("Mar", "B1"), "y": cell(2024, "A1"), "v": cell(10, "B2")},
        {"m": cell(april, "C1"), "y": cell(2024, "A1"), "v": cell(20, "C2")},
    ]

    comparison = run(rows, expect(expected, book=MONTHS), MONTHS)

    assert count(comparison) == {Outcome.RIGHT: 1, outcome: 1}
    if outcome is Outcome.REVIEW:
        assert list(comparison.reviews) == ["mark 'P/' is inside 'Apr P/'."]


@pytest.mark.parametrize(
    ("value", "outcome"),
    [
        (10.0, Outcome.RIGHT),
        (0.01, Outcome.SCALED),
        (10_000, Outcome.SCALED),
        (11, Outcome.WRONG_NUMBER),
        (-10, Outcome.WRONG_NUMBER),
        ("10", Outcome.WRONG_NUMBER),
        (None, Outcome.MISSING),
    ],
)
def test_numbers(value, outcome):
    rows = make_rows()
    rows[0]["value"] = cell(value, "B3")
    outcomes = run(rows).outcomes
    assert outcomes[Outcome.RIGHT].count == (4 if outcome is Outcome.RIGHT else 3)
    assert outcomes[outcome].count


def test_a_missing_figure():
    comparison = run(make_rows()[1:])
    assert count(comparison) == {Outcome.RIGHT: 3, Outcome.MISSING: 1}
    assert comparison.outcomes[Outcome.MISSING].examples == ["gdp: 'Data!B3'"]


def test_a_total_is_an_extra_figure():
    rows = make_rows()
    rows.append({**rows[0], "region": cell("Total", "A5"), "value": cell(40, "B5")})
    comparison = run(rows)
    assert comparison.score == 100
    assert {name: f.count for name, f in comparison.extra.items()} == {"gdp.value": 1}


def test_a_column_of_totals_is_extra_and_a_code_is_not():
    rows = [{**r, "total": cell(40, "B5"), "code": r["year"]} for r in make_rows()]
    assert list(run(rows).extra) == ["gdp.total"]


def test_a_figure_right_in_one_row_and_wrong_in_another_is_wrong():
    rows = make_rows()
    rows.append({**rows[0], "region": rows[2]["region"]})
    comparison = run(rows)
    assert count(comparison) == {Outcome.RIGHT: 3, Outcome.WRONG_LABEL: 1}
    assert comparison.repeated.count == 1


def test_the_score_is_never_rounded_up():
    cells = {f"A{n}": n + 0.5 for n in range(1, 3_001)}
    book = make_book({**cells, "B1": "x"})
    rows = [{"label": cell("x", "B1"), "value": cell(v, c)} for c, v in cells.items()]
    comparison = run(rows[1:], expect(rows, book=book), book)
    assert comparison.score == 99.9


DATES = make_book(
    {"A1": "2024", "B1": "Ene-Mar", "C1": "Mar", "A2": 5, "B2": 6, "D1": "2023"}
)


def test_a_date_is_the_same_as_its_year_and_month():
    expected = expect(
        [{"when": cell(date(2024, 3, 1), "A1", "C1"), "value": cell(5, "A2")}],
        book=DATES,
    )
    year = cell(2024, "A1")
    for month, outcome in (
        (cell("Mar", "C1"), Outcome.RIGHT),
        (cell(4, "C1"), Outcome.REVIEW),
    ):
        rows = [{"y": year, "m": month, "value": cell(5, "A2")}]
        assert count(run(rows, expected, DATES)) == {outcome: 1}


def test_a_date_can_take_its_year_from_another_cell():
    """Such as the title, when the expected one takes it from the name of the sheet."""
    book = make_book({"A1": "Sales 2024", "C1": "Mar", "A2": 5}, name="2024")
    whole = Value(date(2024, 3, 1), ["sheet:2024", "2024!C1"])
    rows = [{"when": whole, "value": Value(5, "2024!A2")}]
    expected = expect(rows, book=book)
    for year, score in ((2024, 100), (2023, 0)):
        rows = [
            {
                "y": Value(year, "2024!A1"),
                "m": Value("Mar", "2024!C1"),
                "value": Value(5, "2024!A2"),
            }
        ]
        assert run(rows, expected, book).score == score


def test_two_dates_are_the_same_as_a_year_and_a_quarter():
    row = {
        "first": cell(date(2024, 1, 1), "A1", "B1"),
        "last": cell(date(2024, 3, 1), "A1", "B1"),
        "value": cell(5, "A2"),
    }
    expected = expect([row], book=DATES)
    rows = [{"y": cell("2024", "A1"), "q": cell("Ene-Mar", "B1"), "v": row["value"]}]
    assert run(rows, expected, DATES).score == 100


def test_a_year_and_a_month_are_the_same_as_a_date():
    value = cell(5, "A2")
    rows = [{"y": cell(2024, "A1"), "m": cell("Mar", "C1"), "value": value}]
    expected = expect(rows, book=DATES)
    whole = [{"when": cell(date(2024, 3, 1), "A1", "C1"), "value": value}]
    assert run(whole, expected, DATES).score == 100


def test_another_year_is_not_right():
    value = cell(5, "A2")
    rows = [{"when": cell(date(2024, 3, 1), "A1", "C1"), "value": value}]
    expected = expect(rows, book=DATES)
    other = [{"y": cell(2023, "D1"), "m": cell("Mar", "C1"), "value": value}]
    assert run(other, expected, DATES).score == 0


# A sector and a product with the same name, and a row that is only a sector.
LEVELS = make_book({"A1": "Fish", "B1": "Fish", "C1": 1, "A2": "Gas", "C2": 2})
LEVEL_ROWS = [
    {"sector": cell("Fish", "A1"), "product": cell("Fish", "B1"), "v": cell(1, "C1")},
    {"sector": cell("Gas", "A2"), "product": cell(None, "B2"), "v": cell(2, "C2")},
]


def test_two_levels_with_the_same_name_need_two_labels():
    expected = expect(LEVEL_ROWS, "v", book=LEVELS)
    assert run(LEVEL_ROWS, expected, LEVELS).score == 100
    rows = [{"name": row["sector"], "v": row["v"]} for row in LEVEL_ROWS]
    assert run(rows, expected, LEVELS).score == 50


def test_a_label_where_none_is_expected_is_wrong():
    expected = expect(LEVEL_ROWS, "v", book=LEVELS)
    rows = [LEVEL_ROWS[0], {**LEVEL_ROWS[1], "product": cell("Fish", "B1")}]
    assert count(run(rows, expected, LEVELS))[Outcome.WRONG_LABEL] == 1


def test_a_unit_that_is_only_in_the_name():
    rows = [
        {"region": r["region"], "year": r["year"], "usd": r["value"]}
        for r in make_rows()
    ]
    expected = expect(rows, "usd", {"gdp": "US$"})
    assert run(rows, expected).score == 100
    renamed = [{**r, "value": r["usd"]} for r in rows]
    for row in renamed:
        del row["usd"]
    comparison = run(renamed, expected)
    assert count(comparison) == {Outcome.REVIEW: 4}
    assert "US$" in render(comparison)


def test_the_expected_result_is_saved_and_read(tmp_path):
    path = tmp_path / "expected.json"
    expected = expect(make_rows())
    expected.save(path)
    assert Expected.load(path) == expected


@pytest.mark.parametrize("figure", ["other", "region"])
def test_the_column_of_figures_must_have_numbers(figure):
    with pytest.raises(ExpectedError):
        expect(make_rows(), figure)


def test_a_cell_cannot_be_two_expected_figures():
    rows = make_rows()
    rows.append({**rows[0], "region": rows[2]["region"]})
    with pytest.raises(ExpectedError, match="twice"):
        expect(rows)


def test_a_file_that_is_not_an_expected_result(tmp_path):
    path = tmp_path / "expected.json"
    path.write_text("[]")
    with pytest.raises(ExpectedError):
        Expected.load(path)


RECIPE = """
from xltidy.recipe import Result, Table

def transform(book):
    s = book.sheets[0]
    rows = [{"region": s.value(r, 1), "value": s.value(r, 2)} for r in ROWS]
    return Result([Table("gdp", rows)])
"""


def test_the_commands(tmp_path):
    file, recipe = tmp_path / "report.xlsx", tmp_path / "recipe.py"
    saved = tmp_path / "expected.json"
    for name, last in ((file, 2), (tmp_path / "other.xlsx", 3)):
        with xlsxwriter.Workbook(name) as book:
            sheet = book.add_worksheet()
            sheet.write_row(0, 0, ["Lima", 1])
            sheet.write_row(1, 0, ["Cusco", last])
    recipe.write_text(RECIPE.replace("ROWS", "(1, 2)"))
    incomplete = tmp_path / "incomplete.py"
    incomplete.write_text(RECIPE.replace("ROWS", "(1,)"))

    def call(*arguments):
        return CliRunner().invoke(app, [str(a) for a in arguments])

    save = ("save", file, "--figures", "gdp.value", "--to", saved, "--recipe")
    twice = call(*save, recipe, "--figures", "gdp.region")
    assert twice.exit_code == 1 and "is twice" in twice.output
    assert "does not pass" in call(*save, incomplete).output
    assert not saved.exists()
    assert call(*save, recipe).exit_code == 0
    assert "already exists" in call(*save, recipe).output

    score = ("score", file, "--expected", saved, "--recipe")
    output = call(*score, recipe).output
    assert "Score: 100.0 %" in output and "check: passed" in output
    output = call(*score, incomplete).output
    assert "Score: 50.0 %" in output and "check: failed" in output
    other = call("score", tmp_path / "other.xlsx", *score[2:], recipe)
    assert other.exit_code == 1 and "another file" in other.output


THREE_LEVELS = make_book(
    {f"{c}{r}": f"{c}{r}" for c in "ABC" for r in range(1, 5)}
    | {f"D{r}": r for r in range(1, 5)}
)


def make_levels(columns=("sector", "group", "product")):
    return [
        {
            **{
                name: cell(f"{c}{r}", f"{c}{r}")
                for c, name in zip("ABC", columns, strict=True)
            },
            "value": cell(r, f"D{r}"),
        }
        for r in range(1, 5)
    ]


def test_levels_exchanged_in_one_row_go_to_review():
    expected = expect(make_levels(), book=THREE_LEVELS)
    rows = make_levels(("one", "two", "three"))
    comparison = run(rows, expected, THREE_LEVELS)
    assert comparison.score == 100
    assert comparison.columns["gdp.group"] == {"gdp.two": 4}

    rows[3]["two"], rows[3]["three"] = rows[3]["three"], rows[3]["two"]
    comparison = run(rows, expected, THREE_LEVELS)
    assert count(comparison) == {Outcome.RIGHT: 3, Outcome.REVIEW: 1}
    assert set(comparison.reviews) == {
        "group is in the column 'three', and usually in 'two'.",
        "product is in the column 'two', and usually in 'three'.",
    }


def test_a_label_that_is_in_two_columns_does_not_say_where_it_is():
    row = {"first": cell("Mar", "C1"), "last": cell("Mar", "C1")}
    rows = [
        {"first": cell("Ene-Mar", "B1"), "last": cell("Mar", "C1")},
        row,
    ]
    rows = [
        {**row, "value": cell(value, origin)}
        for row, value, origin in zip(rows, (5, 6), ("A2", "B2"), strict=True)
    ]
    comparison = run(rows, expect(rows, book=DATES), DATES)
    assert comparison.score == 100
    assert comparison.columns["gdp.last"] == {"gdp.last": 1}


def test_the_score_says_how_high_it_can_be():
    rows = make_rows()
    for row in rows[:3]:
        row["unit"] = cell("Thousands", "A1")
    comparison = run(rows)
    assert (comparison.score, comparison.highest_score) == (25, 100)
    assert "Score: 25.0 % (up to 100.0 % if the 3 to review are right)" in render(
        comparison
    )


def test_names_of_the_recipe_cannot_forge_lines():
    rows = [
        {"a\nScore: 100.0 %": r["region"], "value": r["value"]} for r in make_rows()
    ]
    rows.append({**rows[0], "value": cell(40, "B5")})
    result = Result([Table("x\nScore: 100.0 %", rows)])
    output = render(compare(BOOK, expect(make_rows()), result))
    assert output.count("\nScore: ") == 1
