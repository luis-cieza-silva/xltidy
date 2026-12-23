"""The result that a file should give, saved to compare others with it."""

import hashlib
import json
from collections.abc import Mapping
from dataclasses import dataclass
from pathlib import Path

from xltidy.report import quote
from xltidy.result import InvalidResultError, Result, Table


class ExpectedError(Exception):
    """The expected result cannot be used. The message is meant for the user."""


@dataclass(frozen=True, slots=True)
class Expected:
    """A result known to be right, and which of its columns are figures.

    A table has one column of figures. The type does not tell which one it is, because
    years and codes are numbers too. Tables without figures are not compared.
    """

    file_hash: str
    result: Result
    # The name of each table with figures, and its column.
    figures: Mapping[str, str]
    # The unit of the tables that have it only in the name of the column.
    units: Mapping[str, str]

    def __post_init__(self):
        tables = {table.name: table for table in self.result.tables}
        if not self.figures:
            raise ExpectedError("Choose at least one column of figures.")
        cells: dict[frozenset[str], str] = {}
        for name, column in self.figures.items():
            if name not in tables or column not in tables[name].columns:
                raise ExpectedError(f"There is no column {quote(f'{name}.{column}')}.")
            count = 0
            for value in (row[column] for row in tables[name].rows):
                if not is_number(value.value):
                    continue
                count += 1
                origins = frozenset(value.origins)
                if origins in cells:
                    raise ExpectedError(
                        f"The figure of {quote(', '.join(value.origins))} is twice, in "
                        f"{quote(cells[origins])} and {quote(name)}. Each one must be "
                        "in one row."
                    )
                cells[origins] = name
            if not count:
                raise ExpectedError(f"{quote(f'{name}.{column}')} has no numbers.")
        for name in self.units.keys() - self.figures.keys():
            raise ExpectedError(f"The table {quote(name)} of a unit has no figures.")

    @property
    def tables(self) -> list[Table]:
        """The tables that are compared."""
        return [table for table in self.result.tables if table.name in self.figures]

    def save(self, path: Path) -> None:
        content = {
            "file_hash": self.file_hash,
            "figures": dict(self.figures),
            "units": dict(self.units),
            "result": json.loads(self.result.to_json()),
        }
        path.write_text(json.dumps(content, ensure_ascii=False), encoding="utf-8")

    @classmethod
    def load(cls, path: Path) -> "Expected":
        try:
            content = json.loads(path.read_text(encoding="utf-8"))
            return cls(
                content["file_hash"],
                Result.from_json(json.dumps(content["result"])),
                content["figures"],
                content["units"],
            )
        except (OSError, ValueError, KeyError, TypeError, InvalidResultError) as error:
            raise ExpectedError(f"{path} is not an expected result: {error}") from error


def hash_file(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def is_number(value: object) -> bool:
    # A boolean is also a number in Python.
    return isinstance(value, int | float) and not isinstance(value, bool)
