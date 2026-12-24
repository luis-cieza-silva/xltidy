from xltidy.accounting import count_numbers
from xltidy.book import Book
from xltidy.detect import FileType
from xltidy.recipe import Discard, Result, Table, Value

from .test_coverage_check import make_sheet

ROWS = [
    ["City", 2023, 2024],
    ["Lima", 1, 2],
    ["Ica", 3, 4],
    ["Total", 4, 6],
    ["n.d.", "5"],
]


def count(used, discarded=(), **options):
    book = Book(
        "report.xlsx", FileType.XLSX, [make_sheet(ROWS), make_sheet([[9]], "B")]
    )
    rows = [{"a": Value(n, origin)} for n, origin in enumerate(used)]
    table = Table("t", rows)
    return count_numbers(book, Result([table], list(discarded)), **options)


def test_every_number_is_in_one_place():
    accounting = count(
        ["Data!C2", "Data!C3", "Data!C1", "Data!C2"],
        [
            Discard("Data", "A1:B1", "header"),
            # Cell by cell, as some recipes do, and one of them twice.
            Discard("Data", "B2", "copy"),
            Discard("Data", "B3", "copy"),
            Discard("Data", "B2:B3", "again"),
            Discard("Data", "A4:C4", "total"),
        ],
        totals={("Data", (4, 2)), ("Data", (4, 3))},
        suspicious={("Data", (2, 2))},
    )

    assert accounting.in_tables == 3
    assert accounting.totals == 2
    header, copy = accounting.discarded["header"], accounting.discarded["copy"]
    assert (header.numbers, header.ranges, header.is_suspicious) == (
        1,
        ["Data!B1"],
        False,
    )
    assert (copy.numbers, copy.ranges, copy.is_suspicious) == (2, ["Data!B2:B3"], True)
    assert "again" not in accounting.discarded and "total" not in accounting.discarded
    assert accounting.texts == {"header": 1, "total": 1}
    # A number saved as text is a number too.
    assert accounting.left_out.ranges == ["Data!B5", "B!A1"]
    assert (accounting.numbers, accounting.outside) == (10, 7)


def test_a_used_number_is_not_discarded():
    accounting = count(["Data!B2"], [Discard("Data", "A1:C5", "all")])

    assert accounting.in_tables == 1
    assert accounting.discarded["all"].numbers == 8
