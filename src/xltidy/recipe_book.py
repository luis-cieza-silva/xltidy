"""What a recipe receives: the workbook, with searches by text.

Searches never choose silently. If a text is missing or appears several times, the
file is not what the recipe expects, and the recipe must stop.
"""

from collections import defaultdict
from collections.abc import Callable
from dataclasses import dataclass
from typing import Literal

from openpyxl.utils import column_index_from_string

from xltidy._shared import is_invisible
from xltidy.book import Book, Cell, CellType, CellValue, Range, Sheet, Visibility
from xltidy.result import FILE_ORIGIN, SHEET_ORIGIN, Value

Match = Literal["exact", "start", "contains"]

_MATCHES: dict[str, Callable[[str, str], bool]] = {
    "exact": lambda text, wanted: text == wanted,
    "start": lambda text, wanted: text.startswith(wanted),
    "contains": lambda text, wanted: wanted in text,
}
_MAX_LISTED = 5


class RecipeError(Exception):
    """The file is not what the recipe expects. The message is for the user."""


@dataclass(frozen=True, slots=True)
class RecipeCell:
    """A cell with content that knows which sheet it is in."""

    sheet: str
    source: Cell
    # Whether Excel hides it, with its sheet, its row or its column.
    hidden: bool = False

    @property
    def value(self) -> CellValue:
        """The value saved in the file, which can differ from what Excel shows."""
        return self.source.value

    @property
    def text(self) -> str:
        """The value as text, without extra spaces or line breaks."""
        return "" if self.value is None else " ".join(str(self.value).split())

    @property
    def row(self) -> int:
        return self.source.row

    @property
    def column(self) -> int:
        return self.source.column

    @property
    def type(self) -> CellType:
        return self.source.type

    @property
    def bold(self) -> bool:
        return self.source.bold

    @property
    def indent(self) -> int:
        return self.source.indent

    @property
    def number_format(self) -> str:
        return self.source.number_format

    @property
    def is_invisible(self) -> bool:
        """Whether it looks empty in Excel, for its color or its number format."""
        return is_invisible(self.source)

    @property
    def coordinate(self) -> str:
        """The cell without its sheet, such as "B5", to write a range of a discard."""
        return self.source.coordinate

    @property
    def origin(self) -> str:
        """Where the cell is, such as "Table 1!C7"."""
        return f"{self.sheet}!{self.source.coordinate}"


class RecipeSheet:
    def __init__(self, sheet: Sheet, *, with_hidden: bool):
        self._sheet = sheet
        is_hidden_sheet = sheet.visibility is not Visibility.VISIBLE
        self._cells = {}
        for position, cell in sorted(sheet.cells.items()):
            hidden = is_hidden_sheet or sheet.is_hidden(cell)
            if with_hidden or not hidden:
                self._cells[position] = RecipeCell(sheet.name, cell, hidden)
        self._rows: dict[int, list[RecipeCell]] = defaultdict(list)
        self._columns: dict[int, list[RecipeCell]] = defaultdict(list)
        for (row, column), cell in self._cells.items():
            self._rows[row].append(cell)
            self._columns[column].append(cell)

    @property
    def name(self) -> str:
        return self._sheet.name

    @property
    def name_origin(self) -> str:
        """The origin of a value taken from the name of the sheet."""
        return f"{SHEET_ORIGIN}{self.name}"

    @property
    def cells(self) -> list[RecipeCell]:
        """Every cell with content, row by row."""
        return list(self._cells.values())

    @property
    def merged(self) -> list[Range]:
        return list(self._sheet.merged)

    @property
    def print_areas(self) -> list[Range]:
        """What the file says to print, if it does. `(row, column) in area` works.

        It is a hint: calculations can be outside, and also the newest data.
        """
        return list(self._sheet.print_areas)

    def row(self, number: int) -> list[RecipeCell]:
        """The cells with content in a row, from left to right."""
        return list(self._rows.get(number, ()))

    def column(self, column: int | str) -> list[RecipeCell]:
        """The cells with content in a column, from top to bottom."""
        return list(self._columns.get(_column_number(column), ()))

    def cell(self, row: int, column: int | str) -> RecipeCell | None:
        """The cell in that position, or None if it has no content or is hidden."""
        return self._cells.get((row, _column_number(column)))

    def merged_cell(self, row: int, column: int | str) -> RecipeCell | None:
        """Like `cell`, but any part of a merged range gives the cell with its value.

        Useful for a header that covers several columns.
        """
        position = (row, _column_number(column))
        for block in self._sheet.merged:
            if position in block:
                return self._cells.get((block.first_row, block.first_column))
        return self._cells.get(position)

    def value(self, row: int, column: int | str) -> Value:
        """The value in that position with its origin, even if it is empty."""
        cell = self.cell(row, column)
        if cell is not None:
            return Value(cell.value, cell)
        empty = Range(row, _column_number(column), row, _column_number(column))
        coordinate = str(empty).split(":")[0]
        if (row, empty.first_column) in self._sheet.cells:
            raise RecipeError(
                f"{self.name}!{coordinate} is hidden. Use book.with_hidden() if it "
                "belongs to the table."
            )
        return Value(None, f"{self.name}!{coordinate}")

    def find(self, text: str, match: Match = "exact") -> RecipeCell:
        """The only cell with that text. Fail if there is none, or more than one."""
        found = self.find_all(text, match)
        if len(found) == 1:
            return found[0]
        if not found:
            raise RecipeError(
                f"Sheet {self.name!r} has no cell with the text {text!r}."
            )
        where = ", ".join(cell.source.coordinate for cell in found[:_MAX_LISTED])
        more = ", ..." if len(found) > _MAX_LISTED else ""
        raise RecipeError(
            f"Sheet {self.name!r} has {len(found)} cells with the text {text!r}: "
            f"{where}{more}."
        )

    def find_all(self, text: str, match: Match = "exact") -> list[RecipeCell]:
        """Every cell with that text, ignoring capital letters and extra spaces."""
        matches, wanted = _MATCHES[match], _normalize(text)
        if not wanted:
            raise ValueError("The text to search for is empty.")
        return [c for c in self._cells.values() if matches(_normalize(c.text), wanted)]


class RecipeBook:
    """A workbook without its hidden content, unless you use `with_hidden`."""

    def __init__(self, book: Book, *, with_hidden: bool = False):
        self._book = book
        self.sheets = [
            RecipeSheet(sheet, with_hidden=with_hidden)
            for sheet in book.sheets
            if with_hidden or sheet.visibility is Visibility.VISIBLE
        ]

    @property
    def name(self) -> str:
        """The name of the file."""
        return self._book.name

    @property
    def name_origin(self) -> str:
        """The origin of a value taken from the name of the file."""
        return f"{FILE_ORIGIN}{self.name}"

    def with_hidden(self) -> "RecipeBook":
        """The same workbook with its hidden content.

        Use it for hidden content that continues the visible table, such as earlier
        years. Discard the rest with a reason. `cell.hidden` tells which one it is.
        """
        return RecipeBook(self._book, with_hidden=True)

    def find_sheet(self, name: str, match: Match = "exact") -> RecipeSheet:
        """The only sheet with that name. Fail if there is none, or more than one."""
        matches, wanted = _MATCHES[match], _normalize(name)
        found = [s for s in self.sheets if matches(_normalize(s.name), wanted)]
        if len(found) == 1:
            return found[0]
        names = ", ".join(repr(sheet.name) for sheet in found or self.sheets)
        if found:
            raise RecipeError(f"Several sheets match {name!r}: {names}.")
        raise RecipeError(f"There is no visible sheet {name!r}. There are: {names}.")


def _column_number(column: int | str) -> int:
    return column_index_from_string(column) if isinstance(column, str) else column


def _normalize(text: str) -> str:
    return " ".join(text.split()).casefold()
