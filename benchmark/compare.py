"""Compare the result of a recipe with the expected one.

There are many right ways to build a table, so names of columns, order and how the
tables are split do not matter. Each expected figure is found by the cell it cites. Then
its number and its labels, such as the region and the year, must be the expected ones.
Each label must also be in the same column in all the rows.

What the rules cannot decide goes to a person, and never counts as right.
"""

import math
import unicodedata
from collections import Counter, defaultdict
from collections.abc import Iterable
from dataclasses import dataclass, field
from datetime import date
from enum import IntEnum
from functools import cache, lru_cache
from itertools import combinations

from benchmark.expected import Expected, is_number
from xltidy._conversions import is_blank
from xltidy._dates import as_plain_date, find_date
from xltidy.book import Book, CellValue, Range
from xltidy.report import Finding, quote
from xltidy.result import FILE_ORIGIN, SHEET_ORIGIN, Result, Value

_SCALES = (100, 1_000, 1_000_000, 1_000_000_000)
# With spaces, so it is not confused with a column called "unit".
_UNIT = "the unit of the table"


class Outcome(IntEnum):
    """How an expected figure ended, from best to worst."""

    RIGHT = 0
    REVIEW = 1
    MISSING_LABEL = 2
    WRONG_LABEL = 3
    SCALED = 4
    WRONG_NUMBER = 5
    MISSING = 6


@dataclass(slots=True)
class Comparison:
    outcomes: dict[Outcome, Finding] = field(
        default_factory=lambda: {outcome: Finding() for outcome in Outcome}
    )
    # What a person must decide, and in how many figures it is.
    reviews: dict[str, int] = field(default_factory=lambda: defaultdict(int))
    # How many figures have a problem in each label, such as "gdp.region".
    labels: dict[str, dict[Outcome, int]] = field(
        default_factory=lambda: defaultdict(lambda: defaultdict(int))
    )
    # In which columns of the result each label is, and in how many figures.
    columns: dict[str, dict[str, int]] = field(
        default_factory=lambda: defaultdict(lambda: defaultdict(int))
    )
    # Numbers that are not expected, by column.
    extra: dict[str, Finding] = field(default_factory=lambda: defaultdict(Finding))
    # Figures that are in more than one row.
    repeated: Finding = field(default_factory=Finding)
    not_compared: list[str] = field(default_factory=list)

    @property
    def total(self) -> int:
        return sum(finding.count for finding in self.outcomes.values())

    @property
    def score(self) -> float:
        """The percentage of figures that are right, never rounded up."""
        return self._get_percentage(Outcome.RIGHT)

    @property
    def highest_score(self) -> float:
        """The score if everything to review is right."""
        return self._get_percentage(Outcome.RIGHT, Outcome.REVIEW)

    def _get_percentage(self, *outcomes: Outcome) -> float:
        count = sum(self.outcomes[outcome].count for outcome in outcomes)
        return math.floor(count * 1_000 / self.total) / 10


@dataclass(frozen=True, slots=True)
class _Label:
    value: CellValue
    key: str
    # What the cells it cites say. The same header can be in several cells.
    contents: frozenset[str]


@dataclass(slots=True)
class _Copy:
    """One place of the result that has an expected figure."""

    table: str
    column: str
    outcome: Outcome
    detail: str
    # The labels that are not right: how they ended, and what to tell.
    labels: dict[str, tuple[Outcome, str]]
    # The columns where each of the others is, if there is only one option.
    columns: dict[str, tuple[str, ...]]


@dataclass(frozen=True, slots=True)
class _Figure:
    """An expected figure, with what the result has for it."""

    table: str
    where: str
    labels: dict[str, _Label]
    copies: list[_Copy]


def compare(book: Book, expected: Expected, result: Result) -> Comparison:
    return _Comparer(book, expected, result).run()


class _Comparer:
    def __init__(self, book: Book, expected: Expected, result: Result):
        self._expected = expected
        self._result = result
        self._sheets = {sheet.name: sheet for sheet in book.sheets}
        self._read = cache(self._read_label)
        # Each expected label column, with all the values it can have.
        self._known: dict[tuple[str, str], set[str]] = defaultdict(set)
        # Labels of any table: a number that is one of them is not an extra figure.
        self._all_keys: set[str] = set()
        self._all_contents: set[str] = set()
        for table in expected.result.tables:
            for name in table.columns:
                if name == expected.figures.get(table.name):
                    continue
                for row in table.rows:
                    label = self._read(row[name])
                    self._all_contents |= label.contents
                    if not is_blank(label.value):
                        self._known[table.name, name].add(label.key)
                        self._all_keys.add(label.key)

    def run(self) -> Comparison:
        places = self._find_places()
        # The columns that have expected figures are not labels.
        columns: dict[int, set[str]] = defaultdict(set)
        for found in places.values():
            for table, _, column in found:
                columns[table].add(column)

        figures: list[_Figure] = []
        for table in self._expected.tables:
            figure = self._expected.figures[table.name]
            for row in table.rows:
                value = row[figure]
                if not is_number(value.value):
                    continue
                labels = {n: self._read(row[n]) for n in table.columns if n != figure}
                if unit := self._expected.units.get(table.name):
                    labels[_UNIT] = _Label(unit, _make_key(unit), frozenset())
                copies = [
                    self._compare_row(table.name, value, labels, place, columns)
                    for place in places.get(frozenset(value.origins), [])
                ]
                figures.append(_Figure(table.name, _locate(value), labels, copies))
        self._review_names(figures)
        self._review_columns(figures)

        comparison = Comparison()
        for figure in figures:
            self._count(comparison, figure)
        self._find_extra(comparison, places, columns)
        comparison.not_compared = [
            table.name
            for table in self._expected.result.tables
            if table.name not in self._expected.figures
        ]
        return comparison

    def _read_label(self, value: Value) -> _Label:
        contents = frozenset(self._read_origin(origin) for origin in value.origins)
        return _Label(value.value, _make_key(value.value), contents - {""})

    def _read_origin(self, origin: str) -> str:
        for prefix in (SHEET_ORIGIN, FILE_ORIGIN):
            if origin.startswith(prefix):
                return _make_key(origin.removeprefix(prefix))
        name, _, coordinate = origin.rpartition("!")
        place = Range.parse(coordinate)
        sheet = self._sheets.get(name)
        cell = sheet and sheet.cells.get((place.first_row, place.first_column))
        return _make_key(cell.value) if cell else ""

    def _find_places(self) -> dict[frozenset[str], list[tuple[int, int, str]]]:
        """Return where the result has each expected figure: table, row and column."""
        by_cell: dict[str, set[frozenset[str]]] = defaultdict(set)
        for table in self._expected.tables:
            for row in table.rows:
                value = row[self._expected.figures[table.name]]
                if is_number(value.value):
                    for origin in value.origins:
                        by_cell[origin].add(frozenset(value.origins))
        places = defaultdict(list)
        for index, table in enumerate(self._result.tables):
            for number, row in enumerate(table.rows):
                for column, value in row.items():
                    if is_blank(value.value):
                        continue
                    for cells in {c for o in value.origins for c in by_cell.get(o, ())}:
                        if cells <= set(value.origins):
                            places[cells].append((index, number, column))
        return places

    def _compare_row(self, name, value, labels, place, columns) -> _Copy:
        index, number, column = place
        table = self._result.tables[index]
        row = table.rows[number]
        names = [n for n in table.columns if n not in columns[index]]
        found = {n: self._read(row[n]) for n in names}
        outcome = _compare_numbers(value.value, row[column].value)
        copy = _Copy(table.name, column, outcome, "", {}, {})
        if outcome is not Outcome.RIGHT:
            copy.detail = f"{value.value!r}, and the result has {row[column].value!r}"
        # The unit is in the same name as in the expected table.
        if column == self._expected.figures[name]:
            labels = {n: label for n, label in labels.items() if n != _UNIT}
        known = {n: self._known.get((name, n), set()) for n in labels}
        copy.labels, copy.columns = _compare_labels(labels, found, known)
        return copy

    def _review_names(self, figures) -> None:
        """Send to review the labels that may be in the name of the table or column.

        That is only possible if all the figures of the column have the same label.
        """
        groups = defaultdict(list)
        for figure in figures:
            for copy in figure.copies:
                for name, label in figure.labels.items():
                    key = (copy.table, copy.column, figure.table, name)
                    groups[key].append((label, copy))
        for (table, column, _, label), members in groups.items():
            if len({expected.key for expected, _ in members}) > 1:
                continue
            outcomes = [copy.labels.get(label) for _, copy in members]
            if all(o and o[0] is Outcome.MISSING_LABEL for o in outcomes):
                text = (
                    f"{label} {quote(members[0][0].value)} is not in the rows. Is it "
                    f"in the name of the table or column, {quote(f'{table}.{column}')}?"
                )
                for _, copy in members:
                    copy.labels[label] = Outcome.REVIEW, text

    def _review_columns(self, figures: list[_Figure]) -> None:
        """Send to review the labels that are not in their usual column.

        The names of the columns can be any, but a sector must not be in the column of
        the products in some rows.
        """
        groups = defaultdict(list)
        for figure in figures:
            for copy in figure.copies:
                for name, columns in copy.columns.items():
                    groups[copy.table, figure.table, name].append((columns, copy))
        for (_, _, name), members in groups.items():
            [(usual, _)] = Counter(columns for columns, _ in members).most_common(1)
            for columns, copy in members:
                if columns != usual:
                    here, there = (
                        " and ".join(map(quote, c)) for c in (columns, usual)
                    )
                    text = f"{name} is in the column {here}, and usually in {there}."
                    copy.labels[name] = Outcome.REVIEW, text

    def _count(self, comparison: Comparison, figure: _Figure) -> None:
        where, copies = f"{figure.table}: {figure.where}", figure.copies
        if not copies:
            comparison.outcomes[Outcome.MISSING].add(where, 0)
            return
        if len(copies) > 1:
            comparison.repeated.add(f"{where}, {len(copies)} times", 0)
        # A figure that is right in one row and wrong in another is wrong.
        outcomes = [
            max(copy.outcome, *(o for o, _ in copy.labels.values()), Outcome.RIGHT)
            for copy in copies
        ]
        worst = max(outcomes)
        copy = copies[outcomes.index(worst)]
        details = [copy.detail] if copy.detail else []
        for name, columns in copy.columns.items():
            place = f"{copy.table}.{' and '.join(columns)}"
            comparison.columns[f"{figure.table}.{name}"][place] += 1
        for label, (outcome, text) in copy.labels.items():
            comparison.labels[f"{figure.table}.{label}"][outcome] += 1
            if outcome is Outcome.REVIEW:
                comparison.reviews[text] += 1
            elif outcome is worst:
                details.append(text)
        comparison.outcomes[worst].add(". ".join([where, *details]), 0)

    def _find_extra(self, comparison, places, columns) -> None:
        expected = {place for found in places.values() for place in found}
        for index, table in enumerate(self._result.tables):
            for number, row in enumerate(table.rows):
                for column, value in row.items():
                    if (
                        not is_number(value.value)
                        or (index, number, column) in expected
                    ):
                        continue
                    label = self._read(value)
                    is_label = column not in columns[index] and (
                        label.key in self._all_keys
                        or label.contents & self._all_contents
                    )
                    if not is_label:
                        comparison.extra[f"{table.name}.{column}"].add(
                            f"{_locate(value)}, {value.value!r}", 0
                        )


def _compare_numbers(expected: int | float, found: CellValue) -> Outcome:
    if not is_number(found):
        return Outcome.WRONG_NUMBER
    if _is_same(expected, found):
        return Outcome.RIGHT
    if any(
        _is_same(expected, found * s) or _is_same(expected * s, found) for s in _SCALES
    ):
        return Outcome.SCALED
    return Outcome.WRONG_NUMBER


def _is_same(one: int | float, other: int | float) -> bool:
    return math.isclose(one, other, rel_tol=1e-12, abs_tol=0)


def _compare_labels(
    expected: dict[str, _Label], columns: dict[str, _Label], known: dict[str, set[str]]
) -> tuple[dict[str, tuple[Outcome, str]], dict[str, tuple[str, ...]]]:
    """Return the labels that are not right and why, and where the others are."""
    columns = {n: label for n, label in columns.items() if not is_blank(label.value)}
    names, found = list(columns), list(columns.values())
    pending = {n: label for n, label in expected.items() if not is_blank(label.value)}
    blank = expected.keys() - pending.keys()
    times_expected = Counter(label.key for label in pending.values())
    times_found = Counter(label.key for label in found)
    # Each label of the result is used once: two levels can have the same name.
    unused = list(range(len(found)))
    problems: dict[str, tuple[Outcome, str]] = {}
    places: dict[str, tuple[str, ...]] = {}

    for needs_same_cell in (True, False):
        for name, label in list(pending.items()):
            for index in unused:
                other = found[index]
                if label.key != other.key or (
                    needs_same_cell and label.contents != other.contents
                ):
                    continue
                unused.remove(index)
                del pending[name]
                if times_expected[label.key] == times_found[label.key] == 1:
                    places[name] = (names[index],)
                break

    # A date and its parts say the same. Two dates can share a column with the year.
    used_parts: set[int] = set()
    for name, label in list(pending.items()):
        options = _find_date_parts(label, found, unused)
        if not options:
            continue
        # The best option is the one that cites the same cells.
        options.sort(key=lambda parts: not label.contents <= _join(found, parts))
        parts = options[0]
        used_parts |= set(parts)
        del pending[name]
        if not label.contents <= _join(found, parts):
            texts = " and ".join(quote(found[i].value) for i in parts)
            problems[name] = (
                Outcome.REVIEW,
                f"{name} {quote(label.value)} comes from other cells, as {texts}.",
            )
        elif len(options) == 1:
            places[name] = tuple(names[i] for i in parts)
    unused = [index for index in unused if index not in used_parts]

    for name, label in pending.items():
        if label.contents and label.contents <= _join(found, unused):
            texts = ", ".join(
                quote(found[i].value)
                for i in unused
                if found[i].contents & label.contents
            )
            problems[name] = (
                Outcome.REVIEW,
                f"{name} {quote(label.value)} is written as {texts}.",
            )
            continue
        # Also in a text that is already another label, as a mark in "April P/".
        inside = [text.value for text in found if _is_inside(label, text)]
        if inside:
            problems[name] = (
                Outcome.REVIEW,
                f"{name} {quote(label.value)} is inside {quote(inside[0])}.",
            )
            continue
        other = [found[i].value for i in unused if found[i].key in known[name]]
        if other:
            text = f"{name} is {quote(label.value)}, and the result has "
            problems[name] = Outcome.WRONG_LABEL, text + quote(other[0])
        else:
            text = f"{name} {quote(label.value)} is not in the row"
            problems[name] = Outcome.MISSING_LABEL, text

    present = {label.key for label in expected.values()}
    for name in blank:
        for index in unused:
            key = found[index].key
            if key in known[name] and key not in present:
                text = f"{name} is empty, and the result has "
                problems[name] = Outcome.WRONG_LABEL, text + quote(found[index].value)
    return problems, places


def _is_inside(label: _Label, text: _Label) -> bool:
    """Tell whether a text from the same cells has the whole words of a label."""
    if not label.contents or not label.contents <= text.contents:
        return False
    words, wanted = (
        " ".join(_make_key(word) for word in part.key.split()) for part in (text, label)
    )
    return f" {wanted} " in f" {words} "


def _join(found: list[_Label], indexes: Iterable[int]) -> frozenset[str]:
    return frozenset().union(*(found[i].contents for i in indexes))


def _find_date_parts(
    label: _Label, found: list[_Label], unused: Iterable[int]
) -> list[tuple[int, ...]]:
    """Return the labels of the result that say the same date, or part of it."""
    value = as_plain_date(label.value)
    if type(value) is date:
        # The year and the month in two columns, or all in one text.
        return [
            pair
            for pair in combinations(range(len(found)), 2)
            if _is_date(value, *(found[i].value for i in pair))
        ] or [
            (i,)
            for i in unused
            if label.contents <= found[i].contents and _is_date(value, found[i].value)
        ]
    options = []
    for i, other in enumerate(found):
        whole = as_plain_date(other.value)
        if type(whole) is date and label.contents <= other.contents:
            is_year = label.key == str(whole.year)
            if is_year or _is_date(whole, whole.year, label.value):
                options.append((i,))
    return options


@cache
def _is_date(value: date, *parts: CellValue) -> bool:
    return find_date(value, list(parts)) is not None


# In Python 1, 1.0 and True are the same key, unless the cache looks at the type.
@lru_cache(maxsize=None, typed=True)
def _make_key(value: CellValue) -> str:
    """Write a label in one way, so that 2024 and "2024" are the same."""
    value = as_plain_date(value)
    if value is None:
        return ""
    if isinstance(value, float) and value.is_integer():
        value = int(value)
    text = " ".join(unicodedata.normalize("NFC", str(value)).split()).casefold()
    return text.strip("()[]:. ") or text


def _locate(value: Value) -> str:
    return quote(", ".join(value.origins))
