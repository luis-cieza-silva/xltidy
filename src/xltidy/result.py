"""What a recipe returns. Everything is checked when it is created.

The result travels as JSON from the container where the recipe runs. That JSON was
written by untrusted code, so reading it applies the same checks.
"""

import json
import math
import re
from collections.abc import Iterable, Mapping
from dataclasses import dataclass, field
from datetime import date, datetime, time, timedelta
from typing import Any, Protocol

from xltidy.book import CellValue, Range

# Excel does not allow ":" in the name of a sheet, so these cannot be confused with
# the origin of a cell.
SHEET_ORIGIN = "sheet:"
FILE_ORIGIN = "file:"


class InvalidResultError(Exception):
    """The recipe returned something that breaks the contract."""


class HasOrigin(Protocol):
    @property
    def origin(self) -> str: ...


Origin = str | HasOrigin


@dataclass(frozen=True, slots=True, init=False)
class Value:
    """A value of a table and where it came from.

    Each origin is a cell, a text such as "Table 1!C7", or the `name_origin` of a sheet
    or a book. An empty value also has an origin: the empty cell.
    """

    value: CellValue
    origins: tuple[str, ...]

    def __init__(self, value: CellValue, origins: Origin | Iterable[Origin]):
        if isinstance(value, Value):
            raise InvalidResultError(
                f"{value!r} is already a Value, and has its origin. Use it without "
                "another Value, or take its .value."
            )
        if not isinstance(value, CellValue):
            hint = " Use cell.value." if hasattr(value, "origin") else ""
            raise InvalidResultError(
                f"{value!r} is not a type that a table can have.{hint}"
            )
        if isinstance(value, float) and not math.isfinite(value):
            raise InvalidResultError(f"{value!r} is not a number that can be saved.")
        cleaned = _clean_origins(origins)
        if not cleaned:
            raise InvalidResultError(f"The value {value!r} has no origin.")
        object.__setattr__(self, "value", value)
        object.__setattr__(self, "origins", cleaned)


@dataclass(frozen=True, slots=True)
class Table:
    """A table with a name. Each row maps the name of a column to a `Value`.

    If some rows come from hidden content, xltidy adds a column that marks them. Its
    name can be changed, to have it in the language of the file.
    """

    name: str
    rows: list[Mapping[str, Value]]
    hidden_column: str = "hidden_in_excel"

    def __post_init__(self):
        _require_text(self.name, "The name of a table")
        if not self.rows:
            raise InvalidResultError(
                f"Table {self.name!r} has no rows. The recipe created it with an empty "
                "list, so its searches found nothing. Print what each one finds to see "
                "which one fails."
            )
        columns = self.columns
        if not columns:
            raise InvalidResultError(f"Table {self.name!r} has no columns.")
        for column in [*columns, self.hidden_column]:
            _require_text(column, f"The name of a column in table {self.name!r}")

        seen: dict[tuple, int] = {}
        for number, row in enumerate(self.rows, start=1):
            if row.keys() != self.rows[0].keys():
                different = ", ".join(sorted(map(repr, row.keys() ^ set(columns))))
                raise InvalidResultError(
                    f"Row {number} of table {self.name!r} does not have the same "
                    f"columns as the first one: {different}. If a row has nothing "
                    "there, use Value(None, origin) with its empty cell."
                )
            for column in columns:
                if not isinstance(row[column], Value):
                    raise InvalidResultError(
                        f"Row {number} of table {self.name!r} has {row[column]!r} in "
                        f"{column!r}. Use Value(value, origin)."
                    )
            # The type matters: 1 and True are equal in Python.
            content = tuple((type(row[c].value), row[c].value) for c in columns)
            if content in seen:
                raise InvalidResultError(
                    f"Rows {seen[content]} and {number} of table {self.name!r} are "
                    "the same. A column that tells them apart may be missing."
                )
            seen[content] = number

    @property
    def columns(self) -> list[str]:
        return list(self.rows[0])


@dataclass(frozen=True, slots=True)
class Discard:
    """Content that is not in any table, and why."""

    sheet: str
    cells: str
    reason: str

    def __post_init__(self):
        _require_text(self.sheet, "The sheet of a discard")
        _require_text(self.reason, f"The reason to discard {self.sheet}!{self.cells}")
        _check_range(self.cells)


@dataclass(frozen=True, slots=True, init=False)
class Total:
    """A total of the file and the cells that add up to it.

    The parts can be ranges, such as "Table 1!B2:B9". The tolerance is the largest
    difference that rounding can explain.
    """

    total: str
    parts: tuple[str, ...]
    tolerance: float = 0

    def __init__(
        self,
        total: Origin,
        parts: Origin | Iterable[Origin],
        tolerance: float = 0,
    ):
        totals = _clean_origins(total, cells_only=True)
        if len(totals) != 1 or ":" in totals[0].rpartition("!")[2]:
            raise InvalidResultError("A total must be one cell.")
        cleaned = _clean_origins(parts, cells_only=True, allow_ranges=True)
        if not cleaned:
            raise InvalidResultError(
                f"The total {totals[0]} has no parts. The recipe gave an empty list. "
                "Give the cells that add up to it, or do not declare it."
            )
        is_number = isinstance(tolerance, int | float) and not isinstance(
            tolerance, bool
        )
        if not is_number or not math.isfinite(tolerance) or tolerance < 0:
            raise InvalidResultError(
                f"The tolerance of {totals[0]} must be a number, zero or more."
            )
        object.__setattr__(self, "total", totals[0])
        object.__setattr__(self, "parts", cleaned)
        object.__setattr__(self, "tolerance", tolerance)


@dataclass(frozen=True, slots=True)
class Correction:
    """Characters that an old conversion damaged, such as "¥" in "CA¥A", and the right
    ones.

    The damaged characters cannot have digits, spaces or the letters A to Z, so a
    recipe cannot use it to change a figure or replace one name by another.
    """

    wrong: str
    right: str

    def __post_init__(self):
        _require_text(self.wrong, "The wrong characters of a correction")
        _require_text(self.right, "The right characters of a correction")
        name = f"The correction of {self.wrong!r} by {self.right!r}"
        # A damaged "ó" can be "Ã³", so only digits are refused there.
        if any(c.isdecimal() for c in self.wrong) or any(
            c.isnumeric() for c in self.right
        ):
            raise InvalidResultError(f"{name} cannot have numbers.")
        # A damaged "à" is "Ã" and a space that is not the usual one.
        if any(c.isascii() and (c.isspace() or c.isalpha()) for c in self.wrong):
            raise InvalidResultError(
                f"{name} must have only the damaged characters, without the letters "
                "around them."
            )
        if len(self.right) > len(self.wrong):
            raise InvalidResultError(f"{name} cannot make the text longer.")
        if self.wrong == self.right:
            raise InvalidResultError(f"{name} changes nothing.")

    def apply(self, text: str) -> str:
        """Correct a text, except next to a number, where it could change a figure."""
        pattern = rf"(?<!\d){re.escape(self.wrong)}(?!\d)"
        return re.sub(pattern, lambda _: self.right, text)


@dataclass(frozen=True, slots=True)
class Result:
    tables: list[Table]
    discarded: list[Discard] = field(default_factory=list)
    totals: list[Total] = field(default_factory=list)
    corrections: list[Correction] = field(default_factory=list)

    def __post_init__(self):
        for items, kind in (
            (self.tables, Table),
            (self.discarded, Discard),
            (self.totals, Total),
            (self.corrections, Correction),
        ):
            for item in items:
                if not isinstance(item, kind):
                    raise InvalidResultError(f"{item!r} is not a {kind.__name__}.")
        if not self.tables:
            raise InvalidResultError("The result has no tables.")
        names = set()
        for table in self.tables:
            # Excel and some file systems do not tell capital letters apart.
            if table.name.casefold() in names:
                raise InvalidResultError(
                    f"Two tables have the name {table.name!r}. If they are parts of "
                    "the same table, such as one for each sheet, put all their rows "
                    "in one, with a column that tells them apart."
                )
            names.add(table.name.casefold())
        wrong = [correction.wrong for correction in self.corrections]
        if len(set(wrong)) != len(wrong):
            raise InvalidResultError(
                "Two corrections have the same wrong characters, so it is not clear "
                "which one to use."
            )

    def count_values(self) -> int:
        return sum(len(table.rows) * len(table.columns) for table in self.tables)

    def to_json(self) -> str:
        return json.dumps(
            {
                "tables": [
                    {
                        "name": table.name,
                        "hidden_column": table.hidden_column,
                        "columns": table.columns,
                        "rows": [
                            [
                                [_encode(row[c].value), list(row[c].origins)]
                                for c in table.columns
                            ]
                            for row in table.rows
                        ],
                    }
                    for table in self.tables
                ],
                "discarded": [[d.sheet, d.cells, d.reason] for d in self.discarded],
                "totals": [[t.total, list(t.parts), t.tolerance] for t in self.totals],
                "corrections": [[c.wrong, c.right] for c in self.corrections],
            },
            ensure_ascii=False,
            allow_nan=False,
        )

    @classmethod
    def from_json(cls, text: str) -> "Result":
        """Read a result, applying every check. The text is not trusted."""
        try:
            data = json.loads(text)
            return cls(
                tables=[_decode_table(table) for table in data["tables"]],
                discarded=[
                    Discard(sheet, cells, reason)
                    for sheet, cells, reason in data["discarded"]
                ],
                totals=[
                    Total(total, _require_list(parts), tolerance)
                    for total, parts, tolerance in data["totals"]
                ],
                corrections=[
                    Correction(wrong, right) for wrong, right in data["corrections"]
                ],
            )
        except InvalidResultError:
            raise
        except (
            ValueError,
            TypeError,
            KeyError,
            AttributeError,
            OverflowError,
            RecursionError,
        ) as error:
            raise InvalidResultError(f"The result cannot be read: {error}") from error


def _decode_table(data: dict) -> Table:
    columns = _require_list(data["columns"])
    if len(set(columns)) != len(columns):
        raise InvalidResultError(f"Table {data['name']!r} repeats a column.")
    return Table(
        data["name"],
        [
            {
                column: Value(_decode(value), _require_list(origins))
                for column, (value, origins) in zip(columns, row, strict=True)
            }
            for row in _require_list(data["rows"])
        ],
        data["hidden_column"],
    )


def _encode(value: CellValue) -> Any:
    # A datetime is also a date, so it goes first.
    if isinstance(value, datetime):
        return {"datetime": value.isoformat()}
    if isinstance(value, date):
        return {"date": value.isoformat()}
    if isinstance(value, time):
        return {"time": value.isoformat()}
    if isinstance(value, timedelta):
        return {"duration": [value.days, value.seconds, value.microseconds]}
    return value


def _decode(value: Any) -> CellValue:
    if not isinstance(value, dict):
        return value
    [(kind, content)] = value.items()
    if kind == "duration":
        days, seconds, microseconds = content
        return timedelta(days, seconds, microseconds)
    readers = {"datetime": datetime, "date": date, "time": time}
    return readers[kind].fromisoformat(content)


_BAD_ORIGIN = "{!r} is not an origin such as Table 1!C7."
_NO_CELL = (
    "None is not an origin such as Table 1!C7. sheet.cell gives None if the cell is "
    "empty, or if it is hidden and the recipe does not use book.with_hidden()."
)
_NO_CELL_OF_VALUE = (
    f"{_NO_CELL} For an empty value, use sheet.value(row, column), which cites the "
    "empty cell, or Value(None, sheet.name_origin) if the file has no cell for it."
)


def _clean_origins(
    origins: Origin | Iterable[Origin],
    *,
    cells_only: bool = False,
    allow_ranges: bool = False,
) -> tuple[str, ...]:
    if isinstance(origins, str) or hasattr(origins, "origin"):
        origins = [origins]
    no_cell = _NO_CELL if cells_only else _NO_CELL_OF_VALUE
    if origins is None:
        raise InvalidResultError(no_cell)
    if not isinstance(origins, Iterable):
        raise InvalidResultError(_describe_origin(origins))
    cleaned = []
    for origin in origins:
        text = getattr(origin, "origin", origin)
        if text is None:
            raise InvalidResultError(no_cell)
        if not isinstance(text, str):
            raise InvalidResultError(_describe_origin(text))
        for prefix in (SHEET_ORIGIN, FILE_ORIGIN):
            if text.startswith(prefix):
                if cells_only or text == prefix:
                    raise InvalidResultError(f"{text!r} is not a cell.")
                break
        else:
            sheet, _, cells = text.rpartition("!")
            if not sheet:
                raise InvalidResultError(_describe_origin(text))
            _check_range(cells)
            if ":" in cells and not allow_ranges:
                raise InvalidResultError(f"{text!r} must be one cell, not a range.")
        cleaned.append(text)
    return tuple(cleaned)


def _describe_origin(origin: Any) -> str:
    """Say what is wrong with something that is not an origin, and what to use."""
    message = _BAD_ORIGIN.format(origin)
    if isinstance(origin, Value):
        return f"{message} It is a Value: use the cell, or its .origins."
    if not isinstance(origin, str):
        return message
    if _CELLS.fullmatch(origin):
        return (
            f"{message} The name of the sheet is missing. Use the cell itself, or "
            f'f"{{sheet.name}}!{origin}".'
        )
    return f"{message} For the name of a sheet, use sheet.name_origin."


_CELLS = re.compile(r"[A-Z]{1,3}[0-9]+(?::[A-Z]{1,3}[0-9]+)?")
_LINES = re.compile(r"(?P<columns>[A-Z]{1,3}:[A-Z]{1,3})|(?P<rows>[0-9]+:[0-9]+)")


def _check_range(text: str) -> None:
    try:
        Range.parse(text)
    except (ValueError, TypeError) as error:
        hint = _describe_range(text) if isinstance(text, str) else ""
        raise InvalidResultError(f"{error}{hint}") from error


def _describe_range(text: str) -> str:
    """Say how to correct a range that cannot be read."""
    first, _, last = text.partition(":")
    if last and _CELLS.fullmatch(text):
        return " Write first the top left cell, and then the bottom right one."
    if "!" in text:
        cells = text.rpartition("!")[2]
        return f" The sheet goes apart. Use only {cells!r}, as in cell.coordinate."
    if _LINES.fullmatch(text):
        return " Whole rows or columns need both ends, such as A1:A40."
    if first.isdigit() or last.isdigit():
        return " It needs the letter of the column. Use cell.coordinate, such as B5."
    if re.match(r"[A-Z]{4,}[0-9]", text):
        return " Give only the first and the last column, such as A4:F4."
    return ""


def _require_text(text: Any, what: str) -> None:
    if not isinstance(text, str) or not text.strip():
        raise InvalidResultError(f"{what} cannot be empty.")


def _require_list(items: Any) -> list:
    if not isinstance(items, list):
        raise InvalidResultError(f"{items!r} is not a list.")
    return items
