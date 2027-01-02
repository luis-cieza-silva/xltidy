"""Write a repair for the changes of a file that are clear. It does not test it."""

import ast
import pprint
import re
from collections.abc import Callable
from dataclasses import dataclass
from importlib.resources import files
from pathlib import Path

from driftmend._dates import hide_years
from driftmend.compare import FileChange, SheetChange
from driftmend.form import Column, Form, simplify, simplify_exactly
from driftmend.read import read_book
from driftmend.usage import Usage, read_usage

_READER = "read_known"
_FORMS = "FORMS"
_MARK = "Written by driftmend."
_OTHER_OPTIONS = {"usecols", "index_col", "names", "skipfooter"}
_OTHER_READERS = {"ExcelFile", "load_workbook", "open_workbook"}
_WORD = re.compile(r"[^\W\d_]{3}")
_FIGURE = re.compile(r"[\d.,\s]+")
_Cells = dict[tuple[int, int], object]


class NotRepairable(Exception):
    pass


@dataclass(frozen=True, slots=True)
class Repair:
    script: bytes
    forms_name: str
    forms: bytes


def name_forms_file(script: Path) -> str:
    name = re.sub(r"\W", "_", script.stem)
    return f"{'_' if name[:1].isdigit() else ''}{name}_forms.py"


def read_forms(script: Path) -> list[dict]:
    path = script.parent / name_forms_file(script)
    tree = _parse(script.read_bytes())
    if not _find_reader(tree, path.stem) or not path.exists():
        return []
    try:
        for node in ast.parse(path.read_bytes()).body:
            if isinstance(node, ast.Assign) and ast.unparse(node.targets[0]) == _FORMS:
                return ast.literal_eval(node.value)
    except (SyntaxError, ValueError) as error:
        raise NotRepairable(f"{path.name} could not be read: {error}") from error
    raise NotRepairable(f"{path.name} does not have its forms.")


def reads_as_it_is(file: Path, forms: list[dict]) -> bool:
    cells = _read_cells(file)
    for form in forms:
        sheet = cells.get(form["sheet"])
        if sheet and _has_names(sheet, form["names_at"]):
            is_old = form["sheet"] == form["old_sheet"]
            return is_old and _has_names(sheet, form["old_names_at"], str)
    return True


def write_repair(
    script: Path, before: Path, after: Path, change: FileChange, used: dict
) -> Repair:
    code = script.read_bytes()
    forms_file = script.parent / name_forms_file(script)
    if forms_file.exists() and _MARK not in forms_file.read_text("utf-8", "replace"):
        raise NotRepairable(f"{forms_file.name} is already another file.")
    forms = read_forms(script)
    new_code = _use_reader(code, forms_file.stem)
    cells = _read_cells(before), _read_cells(after)
    form = _Layout(change, used, read_usage(code), cells).describe()
    return Repair(new_code, forms_file.name, _write_forms([*forms, form]))


def _write_forms(forms: list[dict]) -> bytes:
    template = files("driftmend").joinpath("_known_forms.py").read_text("utf-8")
    text = pprint.pformat(forms, width=88, sort_dicts=False, compact=True)
    before, after = template.split(f"\n{_FORMS} = []\n")
    return f"{before}\n{_FORMS} = {text}\n{after}".encode()


def _parse(code: bytes) -> ast.Module:
    try:
        code.decode()
        return ast.parse(code)
    except (UnicodeDecodeError, SyntaxError, ValueError) as error:
        raise NotRepairable("The script is not Python in UTF-8.") from error


def _find_reader(tree: ast.Module, module: str) -> bool:
    return any(
        isinstance(node, ast.ImportFrom)
        and node.module == module
        and any(alias.name == _READER and not alias.asname for alias in node.names)
        for node in tree.body
    )


def _use_reader(code: bytes, module: str) -> bytes:
    tree = _parse(code)
    calls = _find_calls(tree)
    has_reader = _find_reader(tree, module)
    if not calls and not has_reader:
        raise NotRepairable("The script does not call pandas.read_excel.")
    lines = code.splitlines(keepends=True)
    for name in sorted(calls, key=lambda n: (n.lineno, n.col_offset), reverse=True):
        if name.lineno != name.end_lineno:
            raise NotRepairable("The call to read_excel is in several lines.")
        line = lines[name.lineno - 1]
        lines[name.lineno - 1] = (
            line[: name.col_offset] + _READER.encode() + line[name.end_col_offset :]
        )
    if not has_reader:
        imports = [n for n in tree.body if isinstance(n, ast.Import | ast.ImportFrom)]
        last = imports[-1].end_lineno
        end = b"\r\n" if lines[last - 1].endswith(b"\r\n") else b"\n"
        if not lines[last - 1].endswith((b"\n", b"\r")):
            lines[last - 1] += end
        lines.insert(last, end + f"from {module} import {_READER}".encode() + end)
    return b"".join(lines)


def _find_calls(tree: ast.Module) -> list[ast.Attribute]:
    pandas = {
        alias.asname or alias.name
        for node in ast.walk(tree)
        if isinstance(node, ast.Import)
        for alias in node.names
        if alias.name == "pandas"
    }
    names = []
    for node in ast.walk(tree):
        if isinstance(node, ast.Attribute) and node.attr in _OTHER_READERS:
            raise NotRepairable(f"The script reads the file with {node.attr}.")
        if not isinstance(node, ast.Call):
            continue
        name = node.func
        is_pandas = (
            isinstance(name, ast.Attribute)
            and name.attr == "read_excel"
            and isinstance(name.value, ast.Name)
            and name.value.id in pandas
        )
        is_reader = isinstance(name, ast.Name) and name.id == _READER
        if is_pandas or is_reader:
            _find_option_problem(node)
        if is_pandas:
            names.append(name)
    return names


def _find_option_problem(call: ast.Call) -> None:
    options = {keyword.arg: keyword.value for keyword in call.keywords}
    if None in options or len(call.args) > 2:
        raise NotRepairable("The options of read_excel are not written one by one.")
    if other := sorted(options.keys() & _OTHER_OPTIONS):
        raise NotRepairable(f"The script uses read_excel with {other[0]}.")
    for name in ("header", "sheet_name"):
        if isinstance(options.get(name), ast.List | ast.Tuple):
            raise NotRepairable(f"The script uses read_excel with several {name}.")
    sheet = options.get("sheet_name")
    if isinstance(sheet, ast.Constant) and sheet.value is None:
        raise NotRepairable("The script reads all the sheets.")


def _read_cells(file: Path) -> dict[str, _Cells]:
    return {
        sheet.name: {place: cell.value for place, cell in sheet.cells.items()}
        for sheet in read_book(file).sheets
    }


class _Layout:
    def __init__(
        self,
        change: FileChange,
        used: dict,
        usage: Usage,
        cells: tuple[dict[str, _Cells], dict[str, _Cells]],
    ):
        self._usage = usage
        self._sheet = sheet = _find_sheet(change, used)
        self._before, self._after = sheet.before, sheet.after
        self._old_cells = cells[0][self._before.sheet]
        self._new_cells = cells[1][self._after.sheet]
        self._old = {column.index: column for column in self._before.columns}
        self._new = {column.index: column for column in self._after.columns}
        self._used = [int(c) for c in used[self._before.sheet]["columns"]]
        self._places = self._find_places()

    def describe(self) -> dict:
        self._review()
        places = self._places
        old_names = _find_names(self._old_cells, self._before, self._used)
        new_names = _find_names(
            self._new_cells, self._after, [places[c] for c in self._used]
        )
        more = self._after.first_data_row - self._before.first_data_row
        renamed, columns = self._find_renamed(), self._order_columns()
        if [(r, c, _hide_year(n)) for r, c, n in old_names] == [
            (r, c, _hide_year(n)) for r, c, n in new_names
        ]:
            if more or any(places[column] != column for column in self._used):
                raise NotRepairable("The names do not tell the new form from the old.")
            columns = list(range(len(columns)))
        name_rows = self._find_name_rows(more)
        return {
            "old_sheet": self._before.sheet,
            "sheet": self._after.sheet,
            "old_names_at": old_names,
            "names_at": new_names,
            "name_rows": name_rows,
            "names": self._find_written(name_rows),
            "renamed": renamed,
            "columns": columns,
            "more_rows": more,
            "first_data_row": self._after.first_data_row - 1,
        }

    def _find_places(self) -> dict[int, int]:
        places = {pair.before.index: pair.after.index for pair in self._sheet.pairs}
        for index in self._used:
            if index not in self._old:
                raise NotRepairable("The script uses a column that has no name.")
            if found := self._find_same_name(self._old[index]):
                places = {c: place for c, place in places.items() if place != found}
                places[index] = found
        if any(index not in places for index in self._used):
            raise NotRepairable("A column that the script uses is gone.")
        return places

    def _find_same_name(self, column: Column) -> int | None:
        if not self._usage.find_name(column):
            return None
        for take in (lambda c: c.exact_key, lambda c: simplify(c.names[-1])):
            old, new = (
                [c for c in some.values() if c.names and take(c) == take(column)]
                for some in (self._old, self._new)
            )
            if len(old) == len(new) == 1:
                return new[0].index
        return None

    def _review(self) -> None:
        for index in self._used:
            old, new = self._old[index], self._new[self._places[index]]
            for before, after in _pair_names(old, new):
                is_period = hide_years(before) == hide_years(after)
                if before != after and is_period and not _WORD.search(before):
                    raise NotRepairable(
                        f'The script uses "{before}", and now it is "{after}".'
                    )
            kinds = {
                _find_kind(self._old_cells, self._before.first_data_row, index),
                _find_kind(self._new_cells, self._after.first_data_row, new.index),
            }
            if kinds == {"figure", "text"}:
                raise NotRepairable("It is not sure in which row the data starts.")

    def _find_renamed(self) -> list[tuple[int, str, str]]:
        sure = {pair.before.index for pair in self._sheet.pairs if pair.is_sure}
        renamed = []
        for index, place in sorted(self._places.items()):
            if index not in self._used and index not in sure:
                continue
            for before, after in _pair_names(self._old[index], self._new[place]):
                is_other = hide_years(before) != hide_years(after)
                if (
                    before != after
                    and _WORD.search(before)
                    and (is_other or index in self._used and self._is_written(before))
                ):
                    renamed.append((place - 1, after, before))
        return renamed

    def _find_name_rows(self, more: int) -> list[int]:
        first, last = self._before.header
        return [
            row - 1
            for row in range(first, last + 1)
            if not any(
                _find_kind(cells, line, column) == "figure"
                for index in self._used
                for cells, line, column in (
                    (self._old_cells, row, index),
                    (self._new_cells, row + more, self._places[index]),
                )
            )
        ]

    def _is_written(self, name: str) -> bool:
        key = simplify_exactly(name)
        return any(key in simplify_exactly(text) for text in self._usage.texts)

    def _find_written(self, name_rows: list[int]) -> list[tuple[int, int, str]]:
        years = {}
        for index, place in self._places.items():
            for before, after in _pair_names(self._old[index], self._new[place]):
                is_year = before != after and hide_years(before) == hide_years(after)
                if is_year and not self._is_written(before):
                    years[before] = after
        return [
            (row - 1, column - 1, years.get(name, name))
            for (row, column), name in sorted(self._old_cells.items())
            if row - 1 in name_rows and isinstance(name, str) and name.strip()
        ]

    def _order_columns(self) -> list[int | None]:
        last = max(*self._old, *self._places)
        places = [self._places.get(index) for index in range(1, last + 1)]
        taken = set(places)
        known = self._old.keys() | self._new.keys()
        return [
            index - 1
            if place is None and index not in taken and index not in known
            else place and place - 1
            for index, place in enumerate(places, 1)
        ]


def _find_sheet(change: FileChange, used: dict) -> SheetChange:
    names = [name for name, uses in used.items() if uses and uses["columns"]]
    if len(names) != 1:
        raise NotRepairable("The script uses several sheets.")
    sheet = next((s for s in change.sheets if s.before.sheet == names[0]), None)
    if sheet is None:
        raise NotRepairable("The sheet is gone.")
    for form in (sheet.before, sheet.after):
        if not (form.header and form.first_data_row):
            raise NotRepairable("The sheet has no names of columns.")
    return sheet


def _find_names(
    cells: _Cells, form: Form, columns: list[int]
) -> list[tuple[int, int, str]]:
    first, last = form.header
    found = set()
    for column in columns:
        for row in range(first, last + 1):
            for place in range(column, 0, -1):
                text = cells.get((row, place))
                if isinstance(text, str) and text.strip():
                    found.add((row - 1, place - 1, text))
                    break
    if not found:
        raise NotRepairable("The names of the columns are not texts.")
    return sorted(found)


def _pair_names(old: Column, new: Column) -> list[tuple[str, str]]:
    lines = zip(old.written[::-1], new.written[::-1], strict=False)
    return [(str(before), str(after)) for before, after in lines]


def _hide_year(value: object) -> str:
    return re.sub(r"(19|20)\d\d", "#", str(value))


def _has_names(
    cells: _Cells,
    names: list[tuple[int, int, str]],
    read: Callable[[object], str] = _hide_year,
) -> bool:
    return all(
        read(cells.get((row + 1, column + 1))) == read(name)
        for row, column, name in names
    )


def _find_kind(cells: _Cells, row: int, column: int) -> str:
    value = cells.get((row, column))
    if value is None or not str(value).strip():
        return "empty"
    is_text = isinstance(value, str) and not _FIGURE.fullmatch(value)
    return "text" if is_text else "figure"
