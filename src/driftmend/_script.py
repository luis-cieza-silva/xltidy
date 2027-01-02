"""Run a script many times to know what it uses of a file."""

import contextlib
import importlib.util
import json
import os
import re
import sys
import traceback
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from datetime import date, datetime, time, timedelta
from pathlib import Path

from driftmend._figures import (
    COMMA,
    PERIOD,
    UNKNOWN,
    find_mark,
    has_one_group,
    is_code,
    read_figure,
)

FUNCTION = "transform"
_GROUP = 16
_EDGE = 12
_MAX_MESSAGE = 2_000
_WHOLE = "*"
_FindEffect = Callable[..., list[str]]


@dataclass(frozen=True, slots=True)
class _Change:
    sheet: str
    rows: Sequence[int]
    columns: Sequence[int] | None = None
    only_figures: bool = False
    is_mixed: bool = False
    marks: dict[int, str] | None = None

    def apply(self, cells: list[list]) -> None:
        if self.marks is not None:
            for number in self.rows:
                row = cells[number]
                for column in self.columns or range(len(row)):
                    if column < len(row):
                        figure = read_figure(row[column], self.marks[column])
                        row[column] = row[column] if figure is None else figure
            return
        for position, number in enumerate(self.rows):
            row = cells[number]
            for column in self.columns or range(len(row)):
                if column < len(row) and (
                    not self.only_figures or _is_figure(row[column])
                ):
                    row[column] = (
                        mix_value(row[column], position)
                        if self.is_mixed
                        else change_value(row[column])
                    )


class _Workbooks:
    def __init__(self):
        self.target = ""
        self._books: dict[tuple, object] = {}
        self._cells: dict[tuple[str, str], list[list]] = {}
        self.read: set[str] = set()
        self.change: _Change | None = None

    def get_cells(self, sheet: str) -> list[list]:
        return self._cells[self.target, sheet]

    def install(self) -> None:
        from pandas import ExcelFile

        for reader in set(ExcelFile._engines.values()):
            self._wrap(reader)

    def _wrap(self, reader: type) -> None:
        load, get_data = reader.load_workbook, reader.get_sheet_data

        def load_workbook(this, handle, *args, **kwargs):
            name = getattr(handle, "name", None)
            this.driftmend_path = path = _resolve(name) if name else self.target
            key = reader, path, repr((args, kwargs))
            if key not in self._books:
                # Its own handle, because pandas closes the other one.
                source = open(path, "rb") if name else handle  # noqa: SIM115
                book = load(this, source, *args, **kwargs)
                for close in ("close", "release_resources"):
                    if hasattr(book, close):
                        with contextlib.suppress(AttributeError):
                            setattr(book, close, lambda: None)
                if not name:
                    return book
                self._books[key] = book
            return self._books[key]

        def get_sheet_data(this, sheet, *args, **kwargs):
            name = getattr(sheet, "title", None) or sheet.name
            path = getattr(this, "driftmend_path", self.target)
            if (path, name) not in self._cells:
                self._cells[path, name] = get_data(this, sheet)
            cells = self._cells[path, name]
            is_target = path == self.target
            if is_target:
                self.read.add(name)
            cells = [list(row) for row in cells]
            if is_target and self.change and self.change.sheet == name:
                self.change.apply(cells)
            return cells

        reader.load_workbook, reader.get_sheet_data = load_workbook, get_sheet_data


def _resolve(path: object) -> str:
    return os.path.realpath(os.fspath(path)) if not isinstance(path, int) else ""


def change_value(value: object) -> object:
    if isinstance(value, bool):
        return not value
    if isinstance(value, int | float):
        return value * 1.37 + 11
    if isinstance(value, str):
        return "x" + value if value.strip() else value
    if isinstance(value, date | datetime):
        return value + timedelta(days=400)
    if isinstance(value, time):
        return value.replace(hour=(value.hour + 5) % 24)
    return value


def mix_value(value: object, position: int) -> object:
    if value in ("", None):
        return value
    kind = position % 4
    if kind == 0:
        return ""
    if isinstance(value, bool):
        return kind == 1
    if isinstance(value, int | float):
        return {1: 7, 2: -1000 * value - 1, 3: 1000 * value + 1}[kind]
    if isinstance(value, str):
        return {1: "same", 2: "zz" + value, 3: "  A" + value}[kind]
    if isinstance(value, date | datetime):
        return value.replace(year={1: 2001, 2: 1950, 3: 2090}[kind], month=1, day=1)
    return change_value(value)


class _Script:
    def __init__(self, path: Path, workbooks: _Workbooks, folder: str = ""):
        self._path = path
        self._workbooks = workbooks
        self.runs = 0
        sys.path[:0] = [str(path.parent), *([folder] if folder else [])]
        spec = importlib.util.spec_from_file_location("transform_script", path)
        module = importlib.util.module_from_spec(spec)
        sys.modules[spec.name] = module
        spec.loader.exec_module(module)
        self._transform = getattr(module, FUNCTION, None)
        if not callable(self._transform):
            raise TypeError(
                f"It needs a function {FUNCTION}(path) that returns a table."
            )

    def make_table(self, file: str):
        import pandas as pd

        self.runs += 1
        self._workbooks.target = _resolve(file)
        table = self._transform(file)
        if not isinstance(table, pd.DataFrame):
            kind = type(table).__name__
            raise TypeError(f"{FUNCTION} returned {kind}, and not a pandas DataFrame.")
        return table

    def run(self, file: str):
        return show_index(self.make_table(file))

    def describe(self, error: BaseException) -> dict:
        frames = traceback.extract_tb(error.__traceback__)
        own = [f for f in frames if _resolve(f.filename) == _resolve(self._path)]
        return _describe(error, own[-1].lineno if own else None)


def _name_index(table) -> list[str]:
    return [
        str(n) if n is not None else f"index {i}"
        for i, n in enumerate(table.index.names)
    ]


def _has_row_numbers(table) -> bool:
    index = table.index
    return index.nlevels == 1 and index.name is None and index.dtype.kind in "iu"


def show_index(table):
    if _has_row_numbers(table):
        return table
    return table.reset_index(allow_duplicates=True, names=_name_index(table))


def _save_table(table, path: str) -> list[int]:
    show_index(table).to_csv(path, index=False, lineterminator="\n")
    index = table.index
    is_plain = list(index) == list(range(len(index)))
    return (
        [int(n) for n in index[:3]] if _has_row_numbers(table) and not is_plain else []
    )


def _describe(error: BaseException, line: int | None) -> dict:
    if isinstance(error, SyntaxError):
        line = error.lineno
    text = (
        str(error.args[0]) if isinstance(error, KeyError) and error.args else str(error)
    )
    return {
        "type": type(error).__name__,
        "message": text[:_MAX_MESSAGE],
        "line": line,
    }


def _find_differences(table, other) -> list[str]:
    names = [str(name) for name in table.columns]
    if names != [str(name) for name in other.columns] or len(table) != len(other):
        return [_WHOLE]
    different = []
    for position, name in enumerate(names):
        some = table.iloc[:, position].reset_index(drop=True)
        others = other.iloc[:, position].reset_index(drop=True)
        if not some.equals(others) and not _have_same_values(some, others):
            different.append(name)
    return different


def _is_written_alike(table, other) -> bool:
    if _find_differences(table, other) == []:
        return True
    names = [str(name) for name in table.columns]
    if names != [str(name) for name in other.columns] or len(table) != len(other):
        return False
    return all(
        a is b or str(a) == str(b) or (a != a and b != b) or _is_same_figure(a, b)
        for position in range(len(names))
        for a, b in zip(
            table.iloc[:, position].astype(object),
            other.iloc[:, position].astype(object),
            strict=True,
        )
    )


def _is_same_figure(some: object, other: object) -> bool:
    try:
        return float(some) == float(other)
    except (TypeError, ValueError):
        return False


def _have_same_values(some, others) -> bool:
    return all(
        (a is b) or (a == b) is True or bool(a == b) or (a != a and b != b)
        for a, b in zip(some.astype(object), others.astype(object), strict=True)
    )


def _examine(
    script: _Script, workbooks: _Workbooks, file: str, first_rows: dict, plain=None
) -> dict:
    workbooks.read.clear()
    table = script.run(file)
    answer: dict = {
        "columns": [str(name) for name in table.columns],
        "rows": len(table),
        "is_repeatable": not _find_differences(table, script.run(file)),
        "is_plain": plain is None or not _find_differences(show_index(plain), table),
        "sheets": {},
    }
    if not answer["is_repeatable"]:
        return answer

    def find_effect(*change, **options) -> list[str]:
        workbooks.change = _Change(*change, **options)
        try:
            return _find_differences(table, script.run(file))
        except (Exception, SystemExit):
            return [_WHOLE]
        finally:
            workbooks.change = None

    for sheet in sorted(workbooks.read):
        first = first_rows.get(sheet)
        if first is None:
            answer["sheets"][sheet] = None
            continue
        cells = workbooks.get_cells(sheet)
        data = range(first - 1, len(cells))
        used = _find_used(sheet, cells, data, find_effect)
        start = _count_unused_rows(sheet, cells, data, find_effect)
        end = _count_unused_rows(sheet, cells, data[::-1], find_effect)
        answer["sheets"][sheet] = {
            "columns": {str(column + 1): names for column, names in used.items()},
            "unused_first_rows": start,
            "unused_last_rows": end,
            "header_as_data": _count_header_as_data(
                sheet, cells, first - 1, find_effect
            ),
            "misread": _find_misread(script, workbooks, file, sheet, data, table),
            "marks": {
                str(column + 1): found["mark"]
                for column, found in _find_marks(cells, data).items()
            },
        }
    return answer


def _find_marks(cells: list[list], data: range) -> dict[int, dict]:
    columns: dict[int, dict] = {}
    codes = set()
    for row in data:
        for column, value in enumerate(cells[row]):
            if is_code(value):
                codes.add(column)
            elif read_figure(value) is not None:
                columns.setdefault(column, {"rows": []})["rows"].append(row)
    columns = {c: found for c, found in columns.items() if c not in codes}
    for column, found in columns.items():
        found["mark"] = find_mark(cells[row][column] for row in found["rows"])
    known = {found["mark"] for found in columns.values()} & {COMMA, PERIOD}
    for column, found in columns.items():
        if _is_unknown(found) and len(known) == 1 and not known & {*found["mark"]}:
            (found["mark"],) = known
        texts = [cells[row][column] for row in found["rows"]]
        marked = [text for text in texts if re.search(r"[.,]", text)]
        doubtful = [text for text in marked if has_one_group(text)]
        found["example"] = next(iter(doubtful or marked), "").strip()
    return columns


def _find_misread(
    script: _Script,
    workbooks: _Workbooks,
    file: str,
    sheet: str,
    data: range,
    table=None,
) -> dict[str, dict]:
    columns = _find_marks(workbooks.get_cells(sheet), data)

    def matters(some: list[int], mark: str | None = None) -> bool | None:
        marks = {c: mark or _get_mark(columns[c]) for c in some}
        workbooks.change = _Change(sheet, data, some, marks=marks)
        try:
            other = script.run(file)
            return table is None or not _is_written_alike(table, other)
        except (Exception, SystemExit):
            return None
        finally:
            workbooks.change = None

    unknown = [c for c, found in columns.items() if _is_unknown(found)]
    known = [column for column in columns if column not in unknown]
    taken: dict[int, str | None] = {}
    if together := bool(known) and matters(known):
        taken = dict.fromkeys([c for c in known if matters([c])] or known)
    elif together is None:
        taken = dict.fromkeys(c for c in known if matters([c]))
    for column in unknown:
        ways = {mark: matters([column], mark) for mark in (COMMA, PERIOD)}
        if True not in ways.values():
            continue
        same = [mark for mark, is_other in ways.items() if is_other is False]
        taken[column] = same[0] if same else None
    return {
        str(column + 1): {
            **columns[column],
            "rows": [row + 1 for row in columns[column]["rows"]],
            "taken": mark,
        }
        for column, mark in taken.items()
    }


def _is_unknown(found: dict) -> bool:
    return (found["mark"] or "").startswith(UNKNOWN)


def _get_mark(found: dict) -> str:
    return COMMA if found["mark"] == COMMA else PERIOD


def _find_used(
    sheet: str, cells: list[list], data: range, find_effect: _FindEffect
) -> dict[int, list[str]]:
    width = max(map(len, cells), default=0)
    filled = [
        c
        for c in range(width)
        if any(c < len(cells[r]) and cells[r][c] not in ("", None) for r in data)
    ]
    used = {}

    def divide(columns: list[int]) -> None:
        effect = find_effect(sheet, data, columns) or find_effect(
            sheet, data, columns, is_mixed=True
        )
        if not effect:
            return
        if len(columns) == 1:
            used[columns[0]] = effect
            return
        middle = len(columns) // 2
        divide(columns[:middle])
        divide(columns[middle:])

    for start in range(0, len(filled), _GROUP):
        divide(filled[start : start + _GROUP])
    return used


def _count_unused_rows(
    sheet: str, cells: list[list], rows: range, find_effect: _FindEffect
) -> int:
    return sum(
        not find_effect(sheet, [row], only_figures=True)
        for row in rows[:_EDGE]
        if sum(map(_is_figure, cells[row])) > 1
    )


def _count_header_as_data(
    sheet: str, cells: list[list], first: int, find_effect: _FindEffect
) -> int:
    effects = [
        find_effect(sheet, [row])
        for row in range(max(0, first - 3), first)
        if any(value not in ("", None) for value in cells[row])
    ]
    return sum(bool(effect) and effect != [_WHOLE] for effect in effects)


def _is_figure(value: object) -> bool:
    return (
        isinstance(value, int | float)
        and not isinstance(value, bool)
        and value == value
    )


def examine(request: dict) -> dict:
    workbooks = _Workbooks()
    answer: dict = {"tables": {}}
    script = plain = None
    try:
        script = _Script(Path(request["script"]), workbooks, request["folder"])
        for name, (file, path) in request["tables"].items():
            try:
                table = script.make_table(file)
                left_out = _save_table(table, path)
                answer["tables"][name] = {"error": None, "left_out": left_out}
            except (Exception, SystemExit) as error:
                answer["tables"][name] = {"error": script.describe(error)}
            else:
                plain = table if name == "after" else plain
        workbooks.install()
        file, first_rows = request["before"]
        answer["before"] = _examine(script, workbooks, file, first_rows)
    except (Exception, SystemExit) as error:
        found = script.describe(error) if script else _describe_load(error, request)
        return {**answer, "problem": found}
    try:
        file, first_rows = request["after"]
        answer["after"] = _examine(script, workbooks, file, first_rows, plain)
    except (Exception, SystemExit) as error:
        answer["error"] = script.describe(error)
        answer["misread"] = {
            sheet: _find_misread(
                script,
                workbooks,
                file,
                sheet,
                range(first - 1, len(workbooks.get_cells(sheet))),
            )
            for sheet in sorted(workbooks.read)
            if (first := first_rows.get(sheet))
        }
    answer["runs"] = script.runs
    return answer


def _describe_load(error: BaseException, request: dict) -> dict:
    path = _resolve(request["script"])
    frames = traceback.extract_tb(error.__traceback__)
    own = [frame.lineno for frame in frames if _resolve(frame.filename) == path]
    return _describe(error, own[-1] if own else None)


def main() -> None:
    output = os.fdopen(os.dup(1), "wb")
    os.dup2(2, 1)
    answer = examine(json.load(sys.stdin.buffer))
    output.write(json.dumps(answer).encode())
    output.flush()
