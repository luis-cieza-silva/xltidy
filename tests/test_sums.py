import pytest

from xltidy._sums import find_sums, find_sums_of

from .test_coverage_check import make_sheet


def find(rows, totals=()):
    sheet = make_sheet(rows)
    return find_sums(sheet, sheet.cells.keys() - set(totals), set(totals))


@pytest.mark.parametrize(
    ("rows", "total", "parts"),
    [
        ([[10, 20, 30]], (1, 3), [(1, 2), (1, 1)]),
        ([[30, 10, 20]], (1, 1), [(1, 2), (1, 3)]),
        ([[10], [20], [30]], (3, 1), [(2, 1), (1, 1)]),
        # Texts and empty cells between the parts do not matter.
        ([["Lima", 10, "n.d.", None, 20, 30]], (1, 6), [(1, 5), (1, 2)]),
        # The first cells can be something else, such as a year.
        ([[2024, 10, 20, 30]], (1, 4), [(1, 3), (1, 2)]),
        ([[0.1, 0.2, 0.3]], (1, 3), [(1, 2), (1, 1)]),
        ([[-5, 20, 15]], (1, 3), [(1, 2), (1, 1)]),
        # A subtotal of only one city that has sales.
        ([[7, 0, 7]], (1, 3), [(1, 2), (1, 1)]),
    ],
)
def test_a_total_next_to_its_parts(rows, total, parts):
    assert find(rows)[total] == tuple(parts)


def test_subtotals_do_not_count_twice():
    rows = [[3], [1], [2], [70], [30], [40], [73]]

    found = find(rows)

    assert found[7, 1] == ((6, 1), (5, 1), (3, 1), (2, 1))
    # The recipe can say which are the subtotals.
    assert find(rows, totals=[(1, 1), (4, 1)])[7, 1] == found[7, 1]


@pytest.mark.parametrize(
    "rows", [[[5, 5]], [[1, 2, 4]], [[0, 0, 0]], [["10", "20", 30]]]
)
def test_what_is_not_a_total(rows):
    assert not find(rows)


def test_a_long_line_with_both_signs():
    """Nothing stops a sum before the end, so it can have a limit."""
    signs = [100.5, *[7, -13] * 60]
    rows = [[number] for number in [*signs, sum(signs)]]
    assert len(find(rows)[122, 1]) == 121

    numbers = {(row, 1): number for row, [number] in enumerate(rows, start=1)}
    assert (122, 1) not in find_sums_of(
        numbers, set(numbers), set(), max_with_signs=100
    )
