import pytest

from xltidy._units import (
    find_scale,
    find_scale_of_name,
    find_unit_scale,
    is_percentage,
    is_title_with_unit,
    is_unit_of,
    name_says_scale,
    says_scale,
)


@pytest.mark.parametrize(
    ("text", "scale"),
    [
        ("(Thousands of dollars)", 10**3),
        ("Thousand\ntonnes", 10**3),
        ("Miles de soles", 10**3),
        ("En miles", 10**3),
        ("Miles US$", 10**3),
        ("Miles USD", 10**3),
        ("Depósitos (S/ Miles)", 10**3),
        ("R$ mil", 10**3),
        ("Milliers d'euros", 10**3),
        ("Millones de US$", 10**6),
        ("USD millions", 10**6),
        ("Milhões de reais", 10**6),
        ("Miles de millones de pesos", 10**9),
        ("US$ billion", 10**9),
        # A distance, a rate, a name, and texts that say nothing or two things.
        ("Miles", None),
        ("miles per hour", None),
        ("Distance in miles", None),
        ("Deaths per thousand", None),
        ("Per million people", None),
        ("Millionaires", None),
        ("Dollars", None),
        ("", None),
        ("Thousands of tonnes and millions of dollars", None),
    ],
)
def test_scale_of_a_text(text, scale):
    assert find_scale(text) == scale


@pytest.mark.parametrize(
    ("name", "scale"),
    [
        ("value_thousands_usd", 10**3),
        ("valor_miles_usd", 10**3),
        ("valor_miles_de_soles", 10**3),
        ("ventas_en_miles", 10**3),
        ("pbi_millones_soles", 10**6),
        ("miles_de_millones_usd", 10**9),
        ("value_usd", None),
        ("distance_miles", None),
        ("miles_per_day", None),
        ("smiles_total", None),
    ],
)
def test_scale_of_the_name_of_a_column(name, scale):
    assert find_scale_of_name(name) == scale


@pytest.mark.parametrize(
    ("text", "unit", "expected"),
    [
        ("Sales (Thousands of US$)", "US$", True),
        ("Ventas, miles de soles", "soles", True),
        ("Ventas (Miles US$)", "US$", True),
        ("Depósitos (S/ Miles)", "S/", True),
        ("Sales, USD millions", "USD", True),
        ("Sales (Thousands of US$)", "Sales", False),
        ("Thousands of US$", "US$", False),
        ("(Miles de soles)", "soles", False),
        ("Sales", "Sales", False),
    ],
)
def test_title_that_has_its_unit(text, unit, expected):
    assert is_title_with_unit(text, unit) is expected


@pytest.mark.parametrize(
    ("unit", "text", "is_unit"),
    [
        ("soles", "(Miles de soles)", True),
        ("US$", "Sales (Thousands of US$)", True),
        ("dollars", "Dollars, millions", False),
        # Another name of the same currency.
        ("usd", "(Valor FOB expresado en miles de US$)", True),
        ("Dollars", "US$ billion", True),
        ("soles", "Depósitos (S/ Miles)", True),
        ("soles", "Thousands of US$", False),
        ("Sales", "Sales (Thousands of US$)", False),
        ("soles", "(soles)", False),
        ("", "(Miles de soles)", False),
    ],
)
def test_the_unit_of_a_text_with_a_scale(unit, text, is_unit):
    assert is_unit_of(unit, text) == is_unit


@pytest.mark.parametrize(
    ("text", "scale"),
    [
        ("(Miles de soles)", 10**3),
        ("(Valor FOB expresado en miles de US$)", 10**3),
        ("Ventas en miles", 10**3),
        ("Sales, thousands of tonnes", 10**3),
        ("Total\n(in millions of people)", 10**6),
        ("Créditos / Personal (S/ Miles)", 10**3),
        ("Sales US$ billion", 10**9),
        ("Ventas 2023 miles de soles", 10**3),
        ("Cities of more than 2 million people", None),
        ("Income over 3 million dollars", None),
        ("Income over 2,500 million dollars", None),
        ("Programa Mil Millones de Árboles", None),
        ("Soles", None),
    ],
)
def test_scale_of_a_text_that_is_a_unit(text, scale):
    assert find_unit_scale(text) == scale


@pytest.mark.parametrize(
    ("text", "scale", "expected"),
    [
        ("Miles de soles", 10**3, True),
        ("Miles", 10**3, True),
        ("MM US$", 10**6, True),
        # With several units, all of them are there.
        ("Thousands of tonnes and millions of dollars", 10**3, True),
        ("Thousands of tonnes and millions of dollars", 10**6, True),
        ("Millones de soles", 10**3, False),
        ("Distance in miles", 10**3, False),
        ("Soles", 10**3, False),
    ],
)
def test_labels_that_say_a_scale(text, scale, expected):
    assert says_scale(text, scale) is expected


@pytest.mark.parametrize(
    ("name", "scale", "expected"),
    [
        ("value_thousands_usd", 10**3, True),
        ("valor_miles", 10**3, True),
        ("ventas_mm_usd", 10**6, True),
        ("valor_millones_soles", 10**3, False),
        ("smiles_total", 10**3, False),
    ],
)
def test_names_that_say_a_scale(name, scale, expected):
    assert name_says_scale(name, scale) is expected


@pytest.mark.parametrize(
    ("text", "expected"),
    [
        ("(Porcentaje del PBI)", True),
        ("Variación porcentual", True),
        ("Change (%)", True),
        ("Percentiles", False),
        ("(Miles de soles)", False),
    ],
)
def test_texts_that_are_a_percentage(text, expected):
    assert is_percentage(text) is expected
