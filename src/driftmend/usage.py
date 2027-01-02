"""Read what a script names of an Excel file, and in which lines, without running it."""

import ast
import re
from collections import defaultdict
from collections.abc import Iterable
from dataclasses import dataclass, field

from openpyxl.utils import column_index_from_string

from driftmend.form import Column, simplify, simplify_exactly

_LETTERS = re.compile(r"[A-Za-z]{1,3}(?:[:,] ?[A-Za-z]{1,3})*")


@dataclass(slots=True)
class Usage:
    texts: dict[str, set[int]] = field(default_factory=lambda: defaultdict(set))
    numbers: dict[int, set[int]] = field(default_factory=lambda: defaultdict(set))

    def find_name(self, column: Column) -> list[int]:
        return self._find(simplify_exactly, _list_names(column))

    def find_name_without_period(self, column: Column) -> list[int]:
        names = _list_names(column)
        return self._find(simplify, names) if not self.find_name(column) else []

    def tells_apart(self, before: Column, after: Column) -> bool:
        names = [
            {simplify_exactly(name) for name in _list_names(column)}
            for column in (before, after)
        ]
        texts = {simplify_exactly(text) for text in self.texts}
        return all(texts & (some - others) for some, others in (names, names[::-1]))

    def find_sheet(self, name: str) -> list[int]:
        return sorted(self.texts.get(name, ()))

    def find_position(self, column: Column) -> list[int]:
        lines = set(self.numbers.get(column.index - 1, ()))
        for text, found in self.texts.items():
            if _LETTERS.fullmatch(text) and _has_letter(text, column.index):
                lines |= found
        return sorted(lines)

    def _find(self, simplify_name, names: Iterable[str]) -> list[int]:
        wanted = {key for name in names if (key := simplify_name(name))}
        lines = set()
        for text, found in self.texts.items():
            if simplify_name(text) in wanted:
                lines |= found
        return sorted(lines)


def read_usage(code: str | bytes) -> Usage:
    usage = Usage()
    tree = ast.parse(code)
    notes = {id(node.value) for node in ast.walk(tree) if isinstance(node, ast.Expr)}
    for node in ast.walk(tree):
        if not isinstance(node, ast.Constant) or id(node) in notes:
            continue
        if isinstance(node.value, str):
            usage.texts[node.value].add(node.lineno)
        elif isinstance(node.value, int) and not isinstance(node.value, bool):
            usage.numbers[node.value].add(node.lineno)
    return usage


def _list_names(column: Column) -> list[str]:
    return [" ".join(column.names), *column.names[-1:]]


def _has_letter(text: str, index: int) -> bool:
    for part in text.replace(" ", "").split(","):
        ends = [
            column_index_from_string(letters.upper()) for letters in part.split(":")
        ]
        if ends[0] <= index <= ends[-1]:
            return True
    return False
