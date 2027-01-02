import pytest

from driftmend._units import find_scale, find_unit_scale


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
        ("Income over 2.5 million dollars", None),
        ("Income over 1,000 million dollars", None),
        ("Ventas 2024, en miles de soles", 1000),
        ("Sales 2023-2024, thousands of dollars", 1000),
        ("Al 31.12.2024, en miles de soles", 1000),
        ("Cuadro 3. Miles de soles", 1000),
        ("Income over 3 million dollars", None),
        ("Income over 2,500 million dollars", None),
        ("Programa Mil Millones de Árboles", None),
        ("Soles", None),
    ],
)
def test_scale_of_a_text_that_is_a_unit(text, scale):
    assert find_unit_scale(text) == scale
