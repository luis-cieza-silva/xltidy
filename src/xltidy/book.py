"""What a workbook contains, in the same shape for every file format."""

from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from enum import StrEnum

from openpyxl.utils import get_column_letter


class ReadError(Exception):
    """The file cannot be read. The message is meant for the user."""


class CellType(StrEnum):
    TEXT = "text"
    NUMBER = "number"
    DATE = "date"
    BOOLEAN = "boolean"
    ERROR = "error"
    # A formula whose result is not in the file. Its value is None.
    NOT_CALCULATED = "not calculated"


class Visibility(StrEnum):
    VISIBLE = "visible"
    HIDDEN = "hidden"
    # Excel does not list these sheets in its "Unhide" menu.
    VERY_HIDDEN = "very hidden"


CellValue = str | int | float | bool | date | datetime | time | timedelta | None


@dataclass(frozen=True, slots=True)
class Cell:
    """A cell with content. Rows and columns start at 1, as in Excel."""

    row: int
    column: int
    value: CellValue
    type: CellType

    @property
    def coordinate(self) -> str:
        return f"{get_column_letter(self.column)}{self.row}"


@dataclass(slots=True)
class Sheet:
    name: str
    position: int
    visibility: Visibility = Visibility.VISIBLE
    # A chart sheet holds only a chart, so it never has cells.
    is_chart: bool = False
    # Only cells with content, by (row, column).
    cells: dict[tuple[int, int], Cell] = field(default_factory=dict)

    @property
    def used_range(self) -> str | None:
        """The smallest range that covers every cell with content."""
        if not self.cells:
            return None
        rows = [row for row, _ in self.cells]
        columns = [column for _, column in self.cells]
        first = f"{get_column_letter(min(columns))}{min(rows)}"
        last = f"{get_column_letter(max(columns))}{max(rows)}"
        return f"{first}:{last}"


@dataclass(slots=True)
class Book:
    name: str
    sheets: list[Sheet]
    # What the user must know before trusting the values.
    warnings: list[str] = field(default_factory=list)
