"""What a workbook contains, in the same shape for every file format."""

import re
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from enum import StrEnum

from openpyxl.utils import get_column_letter, range_boundaries

from driftmend.detect import FileType

_RANGE = re.compile(r"[A-Z]{1,3}[1-9][0-9]{0,6}(:[A-Z]{1,3}[1-9][0-9]{0,6})?")


class ReadError(Exception):
    pass


class EncryptedError(ReadError):
    def __init__(self, name: str):
        super().__init__(
            f"{name} is encrypted, and driftmend cannot open it. Open it in Excel, "
            "remove the password and save a copy as .xlsx. The password is in File > "
            "Info > Protect Workbook > Encrypt with Password on Windows, and in File > "
            "Passwords on a Mac. If Excel does not ask for a password, turn off "
            "Review > Protect Workbook before saving the copy."
        )


class CellType(StrEnum):
    TEXT = "text"
    NUMBER = "number"
    DATE = "date"
    BOOLEAN = "boolean"
    ERROR = "error"
    NOT_CALCULATED = "not calculated"


class Visibility(StrEnum):
    VISIBLE = "visible"
    HIDDEN = "hidden"
    # Excel does not list these sheets in its "Unhide" menu.
    VERY_HIDDEN = "very hidden"


CellValue = str | int | float | bool | date | datetime | time | timedelta | None


@dataclass(frozen=True, slots=True)
class Cell:
    row: int
    column: int
    value: CellValue
    type: CellType
    bold: bool = False
    indent: int = 0
    number_format: str = "General"
    has_background_color: bool = False

    @property
    def coordinate(self) -> str:
        return f"{get_column_letter(self.column)}{self.row}"


@dataclass(frozen=True, slots=True, order=True)
class Range:
    first_row: int
    first_column: int
    last_row: int
    last_column: int

    @classmethod
    def parse(cls, text: str) -> "Range":
        if not _RANGE.fullmatch(text):
            raise ValueError(f"{text!r} is not a range such as A1:F40 or C7.")
        first_column, first_row, last_column, last_row = range_boundaries(text)
        if first_column > last_column or first_row > last_row:
            raise ValueError(f"{text!r} ends before it starts.")
        return cls(first_row, first_column, last_row, last_column)

    def __str__(self) -> str:
        first = f"{get_column_letter(self.first_column)}{self.first_row}"
        last = f"{get_column_letter(self.last_column)}{self.last_row}"
        return f"{first}:{last}"

    def __contains__(self, position: tuple[int, int]) -> bool:
        row, column = position
        return (
            self.first_row <= row <= self.last_row
            and self.first_column <= column <= self.last_column
        )


@dataclass(slots=True)
class Sheet:
    name: str
    position: int
    visibility: Visibility = Visibility.VISIBLE
    is_chart: bool = False
    cells: dict[tuple[int, int], Cell] = field(default_factory=dict)
    merged: list[Range] = field(default_factory=list)
    hidden_rows: set[int] = field(default_factory=set)
    hidden_columns: set[int] = field(default_factory=set)
    shown_by_merge: set[tuple[int, int]] = field(default_factory=set)

    print_areas: list[Range] = field(default_factory=list)

    def is_printed(self, cell: Cell) -> bool:
        position = (cell.row, cell.column)
        return not self.print_areas or any(position in r for r in self.print_areas)

    def hides(self, row: int, column: int) -> bool:
        if row in self.hidden_rows or column in self.hidden_columns:
            return (row, column) not in self.shown_by_merge
        return False

    def is_hidden(self, cell: Cell) -> bool:
        return self.hides(cell.row, cell.column)

    @property
    def used_range(self) -> Range | None:
        if not self.cells:
            return None
        rows = [row for row, _ in self.cells]
        columns = [column for _, column in self.cells]
        return Range(min(rows), min(columns), max(rows), max(columns))


class WarningKind(StrEnum):
    SCALED = "scaled"
    FILLER = "filler"
    FILLER_SUM = "filler sum"
    HIDDEN = "hidden"
    SHORT_ROW = "short row"
    SAME_COLOR = "same color"
    NO_FORMAT = "no format"
    EMPTY_ZERO = "empty zero"
    COVERED = "covered"
    IMPOSSIBLE_DATE = "impossible date"
    EMPTY_TEXT = "empty text"
    NOT_CALCULATED = "not calculated"
    OLD_RESULT = "old result"
    MACROS = "macros"
    EXTENSION = "extension"
    OTHER = "other"


@dataclass(frozen=True, slots=True)
class BookWarning:
    message: str
    sheet: str | None = None
    cells: tuple[str, ...] = ()
    kind: WarningKind = field(default=WarningKind.OTHER, compare=False)


@dataclass(slots=True)
class Book:
    name: str
    file_type: FileType
    sheets: list[Sheet]
    warnings: list[BookWarning] = field(default_factory=list)
