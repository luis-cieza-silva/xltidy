"""Letters that an old conversion damaged, such as "CA¥A" instead of "CAÑA"."""

import pytest

from xltidy.checks import run_checks
from xltidy.origin_check import check_origins
from xltidy.read import read_book
from xltidy.recipe import Correction, InvalidResultError, Result, Table, Value
from xltidy.save import save

from .test_origin_check import make_book

ENIE = Correction("¥", "Ñ")


def check(book, *values, corrections=(ENIE,)):
    rows = [{"v": Value(*value)} for value in values]
    result = Result([Table("t", rows)], corrections=list(corrections))
    return check_origins(book, result)


@pytest.mark.parametrize(
    ("wrong", "right", "text", "expected"),
    [
        ("¥", "Ñ", "CA¥A Y PI¥A", "CAÑA Y PIÑA"),
        ("Ã±", "ñ", "caÃ±a", "caña"),
        ("Ã³", "ó", "producciÃ³n", "producción"),
        ("Ã¼", "ü", "agÃ¼ero", "agüero"),
        ("Ã\u00a0", "à", "voilÃ\u00a0", "voilà"),
        ("Ã\u00ad", "í", "paÃ\u00ads", "país"),
        ("?", "Ñ", "CA?A", "CAÑA"),
        # Next to a number it could change a figure or a code.
        (",", ".", "0,5% de agua, sal", "0,5% de agua. sal"),
        ("¥", "Ñ", "¥5 CA¥A1/", "¥5 CAÑA1/"),
        # The right characters are not a pattern.
        ("¥¥", "\\g", "CA¥¥A", "CA\\gA"),
    ],
)
def test_what_a_correction_changes(wrong, right, text, expected):
    assert Correction(wrong, right).apply(text) == expected


@pytest.mark.parametrize(
    ("wrong", "right", "message"),
    [
        ("", "Ñ", "cannot be empty"),
        ("¥", " ", "cannot be empty"),
        (None, "Ñ", "cannot be empty"),
        ("1", "7", "cannot have numbers"),
        ("¥", "2", "cannot have numbers"),
        ("³", "²", "cannot have numbers"),
        ("Lima", "Ica", "only the damaged characters"),
        ("A¥", "AÑ", "only the damaged characters"),
        ("¥ ¥", "ÑÑ", "only the damaged characters"),
        ("¥", "Cusco", "cannot make the text longer"),
        ("¥", "¥", "changes nothing"),
    ],
)
def test_corrections_cannot_alter_the_data(wrong, right, message):
    with pytest.raises(InvalidResultError, match=message):
        Correction(wrong, right)


def test_two_corrections_of_the_same_characters():
    with pytest.raises(InvalidResultError, match="not clear"):
        Result(
            [Table("t", [{"v": Value(1, "Data!A1")}])],
            corrections=[ENIE, Correction("¥", "Í")],
        )


def test_a_declared_correction_passes_with_a_warning():
    book = make_book({"A1": "CA¥A DE AZUCAR", "A2": "Lima"})
    values = [("CAÑA DE AZUCAR", "Data!A1"), ("Lima", "Data!A2")]

    report = check(book, *values)

    assert report.passed
    [(message, finding)] = report.warnings.items()
    assert "damaged characters" in message
    # With both texts.
    assert "'CAÑA DE AZUCAR'" in finding.examples[0]
    assert "'CA¥A DE AZUCAR'" in finding.examples[0]
    assert not check(book, *values, corrections=[]).passed


@pytest.mark.parametrize(
    ("value", "content"),
    [
        # Another change, besides the one declared.
        ("CAÑAS", "CA¥A"),
        ("Cusco", "CA¥A"),
        ("CANA", "CA¥A"),
        ("Ñ5", "¥5"),
        # Figures are never corrected.
        (1234, "1¥234"),
        (15, "1¥5"),
    ],
)
def test_any_other_change_still_fails(value, content):
    assert not check(make_book({"A1": content}), (value, "Data!A1")).passed


def test_the_damaged_text_is_still_accepted():
    report = check(make_book({"A1": "CA¥A"}), ("CA¥A", "Data!A1"))

    assert report.passed and not report.warnings


def test_each_text_is_reported_once():
    book = make_book({"A1": "CA¥A", "B1": 1, "C1": 2})
    rows = [
        {"name": Value("CAÑA", "Data!A1"), "n": Value(1, "Data!B1")},
        {"name": Value("CAÑA", "Data!A1"), "n": Value(2, "Data!C1")},
    ]

    report = check_origins(book, Result([Table("t", rows)], corrections=[ENIE]))

    [finding] = report.warnings.values()
    assert finding.count == 1


def test_corrections_travel_and_reach_the_summary(tmp_path):
    book = make_book({"A1": "CA¥A"})
    rows = [{"name": Value("CAÑA", "Data!A1")}]
    result = Result([Table("t", rows)], corrections=[ENIE])
    assert Result.from_json(result.to_json()) == result

    checked = run_checks(book, result)
    [path] = save(tmp_path / "report.xlsx", checked.result, checked.report)

    texts = [cell.value for cell in read_book(path).sheets[-1].cells.values()]
    place = texts.index("Corrected characters")
    assert texts[place : place + 4] == ["Corrected characters", "Right ones", "¥", "Ñ"]
