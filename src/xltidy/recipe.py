"""Everything a recipe needs. This is the only module that recipes import.

A recipe is one file with a function `transform(book)` that receives a `RecipeBook`
and returns a `Result`. It works without AI.
"""

from xltidy.recipe_book import RecipeBook, RecipeCell, RecipeError, RecipeSheet
from xltidy.result import (
    Correction,
    Discard,
    InvalidResultError,
    Result,
    Table,
    Total,
    Value,
)

__all__ = [
    "Correction",
    "Discard",
    "InvalidResultError",
    "RecipeBook",
    "RecipeCell",
    "RecipeError",
    "RecipeSheet",
    "Result",
    "Table",
    "Total",
    "Value",
]
