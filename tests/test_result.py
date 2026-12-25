import json
from datetime import date, datetime, time, timedelta

import pytest

from xltidy.book import Cell, CellType
from xltidy.recipe import Discard, InvalidResultError, Result, Table, Total, Value
from xltidy.recipe_book import RecipeCell


def make_table(*values, name="data"):
    rows = [{"value": Value(v, f"Data!A{n}")} for n, v in enumerate(values, start=1)]
    return Table(name, rows)


def test_json_keeps_types_dates_and_origins():
    values = [
        *(None, "Año", "", 1, 1.0, 0.1 + 0.2, True, -(10**20)),
        *(date(2026, 1, 31), datetime(2026, 1, 31), time(8, 15, 0, 5)),
        *(timedelta(hours=30, microseconds=7), timedelta(days=-1)),
    ]
    result = Result(
        tables=[make_table(*values), Table("b", make_table(1).rows, "oculto")],
        discarded=[Discard("Table 1", "A40:B42", "source")],
        totals=[Total("Data!B9", ["Data!B2:B8", "Data!C1"], tolerance=0.5)],
    )

    copy = Result.from_json(result.to_json())

    assert copy == result
    read = [row["value"].value for row in copy.tables[0].rows]
    assert [type(value) for value in read] == [type(value) for value in values]


def test_origins_can_be_several():
    value = Value("Sector público", ["A!B!C5", "sheet:2005", "file:report.xlsx"])

    assert value.origins == ("A!B!C5", "sheet:2005", "file:report.xlsx")


@pytest.mark.parametrize(
    "origins",
    [[], "", "C7", "!C7", "Data!", "Data!7C", "Data!A1:B2", "sheet:", None, 7, [None]],
)
def test_a_value_needs_a_valid_origin(origins):
    with pytest.raises(InvalidResultError, match=r"origin|range|cell"):
        Value(1, origins)


@pytest.mark.parametrize("value", [float("nan"), float("inf"), [1], {"a": 1}, b"x"])
def test_a_value_must_be_something_a_table_can_have(value):
    with pytest.raises(InvalidResultError):
        Value(value, "Data!A1")


def test_rows_must_have_the_same_columns():
    rows = [{"a": Value(1, "D!A1")}, {"b": Value(2, "D!A2")}]

    with pytest.raises(InvalidResultError, match="Row 2 of table 't'.*'a', 'b'"):
        Table("t", rows)


def test_repeated_rows_are_rejected_even_from_other_cells():
    with pytest.raises(InvalidResultError, match="Rows 1 and 3"):
        make_table("Lima", "Cusco", "Lima")
    # Not repeated: they have different types.
    make_table(1, True, "1")


def test_values_need_their_origin():
    with pytest.raises(InvalidResultError, match=r"Use Value\(value, origin\)"):
        Table("t", [{"a": 1}])


@pytest.mark.parametrize("reason", ["", "  ", None])
def test_a_discard_needs_a_reason(reason):
    with pytest.raises(InvalidResultError, match="The reason to discard Data!A1"):
        Discard("Data", "A1", reason)


@pytest.mark.parametrize("cells", ["", "A", "B2:A1", "A0", "Data!A1", None])
def test_a_discard_needs_a_valid_range(cells):
    with pytest.raises(InvalidResultError):
        Discard("Data", cells, "note")


@pytest.mark.parametrize(
    ("cells", "hint"),
    [
        ("I5:F12", "Write first the top left cell"),
        ("Data!I4", "Use only 'I4'"),
        ("I:I", "need both ends"),
        ("4:4", "need both ends"),
        ("25", "It needs the letter of the column"),
        ("A12:112", "It needs the letter of the column"),
        ("ABCDEF4:ABCDEF12", "only the first and the last column"),
    ],
)
def test_a_wrong_range_says_how_to_correct_it(cells, hint):
    with pytest.raises(InvalidResultError, match=hint) as error:
        Discard("Data", cells, "note")
    # The text of the recipe helps to find the line.
    assert cells in str(error.value)


@pytest.mark.parametrize(
    ("value", "origin", "hint"),
    [
        (1, "B11", "The name of the sheet is missing"),
        (1, "Data", "use sheet.name_origin"),
        (1, Value(2, "Data!B1"), "or its .origins"),
        (Value(2, "Data!B1"), "Data!B1", "is already a Value"),
        (None, None, "sheet.cell gives None"),
        ("", None, r"For an empty value, use sheet.value\(row, column\)"),
        ("a", ["Data!B1", None], r"For an empty value, use sheet.value"),
    ],
)
def test_a_wrong_value_says_how_to_correct_it(value, origin, hint):
    with pytest.raises(InvalidResultError, match=hint):
        Value(value, origin)


def test_a_total_without_a_cell_does_not_need_an_empty_value():
    with pytest.raises(InvalidResultError, match="sheet.cell gives None") as error:
        Total(None, ["Data!B1"])
    assert "sheet.value" not in str(error.value)


@pytest.mark.parametrize(
    ("total", "parts", "tolerance"),
    [
        ("Data!A1:A2", ["Data!B1"], 0),
        ("sheet:Data", ["Data!B1"], 0),
        ("Data!A1", [], 0),
        ("Data!A1", ["file:x"], 0),
        ("Data!A1", ["Data!B1"], -1),
        ("Data!A1", ["Data!B1"], float("inf")),
        ("Data!A1", ["Data!B1"], "1"),
        ("Data!A1", ["Data!B1"], True),
    ],
)
def test_invalid_totals(total, parts, tolerance):
    with pytest.raises(InvalidResultError):
        Total(total, parts, tolerance)


def test_tables_need_different_names_and_some_content():
    with pytest.raises(
        InvalidResultError, match="Two tables have the name 'DATA'.*one"
    ):
        Result([make_table(1), make_table(2, name="DATA")])
    with pytest.raises(InvalidResultError, match="no tables"):
        Result([])
    with pytest.raises(InvalidResultError, match="its searches found nothing"):
        Table("empty", [])
    with pytest.raises(InvalidResultError, match="no columns"):
        Table("empty", [{}])


def valid_data():
    return json.loads(Result([make_table(1)], [Discard("D", "A1", "x")]).to_json())


@pytest.mark.parametrize(
    "change",
    [
        lambda data: data.pop("totals"),
        lambda data: data.update(tables=[]),
        lambda data: data.update(tables="abc"),
        lambda data: data["tables"][0].update(columns=["a", "a"]),
        lambda data: data["tables"][0].update(columns="v"),
        lambda data: data["tables"][0].update(columns=[["a"]]),
        lambda data: data["tables"][0].update(rows=[[]]),
        lambda data: data["tables"][0].update(rows=[[[1, []]]]),
        lambda data: data["tables"][0].update(rows=[[[1, "Data!A1"]]]),
        lambda data: data["tables"][0].update(rows=[[[float("nan"), ["Data!A1"]]]]),
        lambda data: data["tables"][0].update(rows=[[[{"date": "x"}, ["Data!A1"]]]]),
        lambda data: data["tables"][0].update(rows=[[[{"code": "1"}, ["Data!A1"]]]]),
        lambda data: data["tables"][0].update(rows=[[[{}, ["Data!A1"]]]]),
        lambda data: data.update(discarded=[["D", "A1", ""]]),
        lambda data: data.update(discarded=[["D", "A1"]]),
        lambda data: data.update(totals=[["D!A1", "D!B1", 0]]),
        lambda data: data.pop("corrections"),
        lambda data: data.update(corrections=[["Lima", "Ica"]]),
        lambda data: data.update(corrections=["ab"]),
    ],
)
def test_json_from_untrusted_code_is_checked(change):
    data = valid_data()
    Result.from_json(json.dumps(data))
    change(data)

    with pytest.raises(InvalidResultError):
        Result.from_json(json.dumps(data))


@pytest.mark.parametrize("text", ["", "null", "[]", "{", "[" * 100_000])
def test_json_that_is_not_a_result(text):
    with pytest.raises(InvalidResultError):
        Result.from_json(text)


def test_a_discard_can_use_the_coordinate_that_the_message_suggests():
    cell = RecipeCell("Data", Cell(5, 2, "Lima", CellType.TEXT))

    with pytest.raises(InvalidResultError, match="cell.coordinate"):
        Discard(cell.sheet, cell.origin, "note")
    assert Discard(cell.sheet, cell.coordinate, "note").cells == "B5"
