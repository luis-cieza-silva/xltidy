import pytest

from xltidy.book import Visibility
from xltidy.hidden import find_hidden
from xltidy.inspection import render, summarize

from .test_coverage_check import make_sheet
from .test_inspection import make_book

YEARS = [
    ["Region", 2022, 2023, 2024, None, None],
    ["Lima", 1, 2, 3, None, 0.5],
    ["Cusco", 4, 5, 6, None, None],
    ["Puno", 7, 8, 9, None, None],
    ["Source"],
]


def describe(sheet):
    return [block.describe() for block in find_hidden(sheet)]


def test_nothing_is_hidden():
    assert describe(make_sheet(YEARS)) == []
    # Hidden, but empty.
    assert describe(make_sheet(YEARS, hidden_columns={5})) == []


def test_hidden_columns_that_continue_the_table():
    assert describe(make_sheet(YEARS, hidden_columns={2, 3})) == [
        "columns B:C, from B1: 8 cells, similar to the visible table next to it"
    ]


def test_hidden_rows_that_continue_the_table():
    assert describe(make_sheet(YEARS, hidden_rows={3})) == [
        "row 3, from A3: 4 cells, similar to the visible table next to it"
    ]


def test_loose_hidden_content_is_not_like_the_table():
    assert describe(make_sheet(YEARS, hidden_columns={6}, hidden_rows={5})) == [
        "column F, from F2: 1 cell",
        "row 5, from A5: 1 cell",
    ]


def test_a_cell_in_a_hidden_row_and_column_counts_once():
    blocks = find_hidden(make_sheet(YEARS, hidden_columns={2}, hidden_rows={2}))

    assert [(block.where, block.cells) for block in blocks] == [
        ("column B", 4),
        ("row 2", 4),
    ]


@pytest.mark.parametrize("visibility", [Visibility.HIDDEN, Visibility.VERY_HIDDEN])
def test_a_hidden_sheet_is_one_block(visibility):
    sheet = make_sheet(YEARS, visibility=visibility, hidden_columns={2})

    assert describe(sheet) == ["the whole sheet, from A1: 18 cells"]


def test_inspect_describes_the_hidden_content():
    summary = summarize(make_book(make_sheet(YEARS, hidden_columns={2, 3})))

    assert summary["sheets"][0]["hidden_content"]["shown"] == [
        {
            "where": "columns B:C",
            "cells": 8,
            "first": "B1",
            "looks_like_table": True,
        }
    ]
    assert "  Hidden content: columns B:C, from B1: 8 cells" in render(summary)
