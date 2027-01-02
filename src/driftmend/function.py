"""Save a function as a script, with what it uses from outside of it."""

import ast
import builtins
import inspect
import symtable
import sys
import textwrap
from collections.abc import Callable
from dataclasses import dataclass, field
from pathlib import Path
from types import FunctionType, ModuleType

from driftmend._script import FUNCTION


class FunctionError(ValueError):
    pass


@dataclass(slots=True)
class Source:
    name: str
    text: str
    place: str
    folder: Path
    lines: dict[int, int] = field(default_factory=dict)


def find_script(function: Callable) -> Path | None:
    module = sys.modules.get(getattr(function, "__module__", None) or "")
    path = getattr(module, "__file__", None)
    if (
        module is None
        or module.__name__ == "__main__"
        or not path
        or getattr(module, FUNCTION, None) is not function
    ):
        return None
    return Path(path)


def read_function(function: Callable) -> Source:
    if not inspect.isfunction(function) or function.__name__ == "<lambda>":
        raise FunctionError(
            "driftmend needs a function made with def, that takes the path of the "
            "Excel file and returns the table."
        )
    file = function.__globals__.get("__file__")
    source = Source(
        function.__name__,
        "",
        Path(file).name if file else f"the cell of {function.__name__}()",
        Path(file).resolve().parent if file else Path.cwd(),
    )
    writer = _Writer(function, source)
    writer.add(function)
    if function.__name__ != FUNCTION:
        writer.blocks.append(f"{FUNCTION} = {function.__name__}")
    source.text = "\n".join(writer.blocks) + "\n"
    return source


class _Writer:
    def __init__(self, function: FunctionType, source: Source):
        self._function = function
        self._source = source
        self.blocks = ["from __future__ import annotations"]
        self._known: dict[str, object] = {}

    def add(self, item: FunctionType | type) -> None:
        try:
            lines, first = inspect.getsourcelines(item)
        except (OSError, TypeError) as error:
            raise FunctionError(
                f"The code of {item.__name__} could not be read. Save it in a .py file."
            ) from error
        text = textwrap.dedent("".join(lines)).rstrip("\n")
        self._known[item.__name__] = item
        values = _find_values(item)
        for name in _find_outside_names(text):
            if name in values:
                self._add_value(name, values[name])
            elif not hasattr(builtins, name) and name != item.__name__:
                raise FunctionError(
                    f"{item.__name__} uses {name}, which does not exist yet. "
                    f"Define it before you use driftmend."
                )
        start = sum(block.count("\n") + 1 for block in self.blocks) + 1
        self.blocks.append(text)
        if _is_same_file(item, self._function):
            for number in range(text.count("\n") + 1):
                self._source.lines[start + number] = max(first, 1) + number

    def _add_value(self, name: str, value: object) -> None:
        if name in self._known:
            if self._known[name] is not value:
                raise FunctionError(
                    f"{self._source.name} uses two different things called {name}. "
                    "Give one of them another name."
                )
            return
        self._known[name] = value
        if isinstance(value, ModuleType) and value.__name__ != "__main__":
            self.blocks.append(f"import {value.__name__}")
            self.blocks[-1] += f" as {name}" if name != value.__name__ else ""
        elif home := _find_home(value):
            self.blocks.append(f"from {home[0]} import {home[1]}")
            self.blocks[-1] += f" as {name}" if name != home[1] else ""
        elif inspect.isfunction(value) or inspect.isclass(value):
            if value.__name__ != name:
                raise FunctionError(
                    f"{name} is another name of {value.__name__}. "
                    f"Use {value.__name__} in the function."
                )
            self.add(value)
        elif _is_plain(value):
            self.blocks.append(f"{name} = {value!r}")
        else:
            raise FunctionError(
                f"{self._source.name} uses {name}, which is outside of the function "
                f"and cannot be taken with it ({type(value).__name__}). Create it "
                "inside the function."
            )


def _find_values(item: FunctionType | type) -> dict[str, object]:
    if not inspect.isfunction(item):
        return vars(sys.modules[item.__module__])
    function = inspect.unwrap(item)
    values = {**function.__globals__}
    names = function.__code__.co_freevars
    for name, cell in zip(names, function.__closure__ or (), strict=True):
        try:
            values[name] = cell.cell_contents
        except ValueError:
            pass
    return values


def _find_outside_names(text: str) -> list[str]:
    found: dict[str, None] = {}

    def look(table: symtable.SymbolTable, is_top: bool) -> None:
        for symbol in table.get_symbols():
            if is_top:
                is_outside = symbol.is_referenced() and not symbol.is_assigned()
            else:
                is_outside = symbol.is_global() and symbol.is_referenced()
            if is_outside:
                found[symbol.get_name()] = None
        for child in table.get_children():
            look(child, False)

    look(symtable.symtable(_drop_types(text), "function", "exec"), True)
    return list(found)


def _drop_types(text: str) -> str:
    tree = ast.parse(text)
    for node in ast.walk(tree):
        if isinstance(node, ast.arg):
            node.annotation = None
        elif isinstance(node, ast.FunctionDef | ast.AsyncFunctionDef):
            node.returns = None
    return ast.unparse(tree)


def _find_home(value: object) -> tuple[str, str] | None:
    module, name = getattr(value, "__module__", None), getattr(value, "__name__", None)
    if not isinstance(module, str) or not isinstance(name, str):
        return None
    if module == "__main__" or not name.isidentifier():
        return None
    home = sys.modules.get(module)
    return (module, name) if getattr(home, name, None) is value else None


def _is_plain(value: object) -> bool:
    try:
        return ast.literal_eval(repr(value)) == value
    except (ValueError, SyntaxError, TypeError, MemoryError, RecursionError):
        return False


def _is_same_file(item: object, function: FunctionType) -> bool:
    code = getattr(item, "__code__", None)
    return code is not None and code.co_filename == function.__code__.co_filename
