"""Find what the file says about some figures, and their rows do not.

Each figure is right and cites its cell, but nobody can know what it is: the volume or
the prices, in soles or in dollars, or of which region.
"""

import re
import unicodedata
from collections import Counter, defaultdict
from collections.abc import Iterable, Iterator
from dataclasses import dataclass

from openpyxl.utils import get_column_letter

from xltidy._conversions import is_blank, is_mark
from xltidy._dates import is_period
from xltidy.book import Book, Cell, CellType, CellValue, Range, Sheet
from xltidy.coverage_check import Position, find_inside
from xltidy.mark_check import find_mark
from xltidy.mixed_check import Place, find_figures
from xltidy.repeated_labels import RepeatedLabels
from xltidy.report import Report, quote
from xltidy.result import SHEET_ORIGIN, Result, Table

_JOINED = (
    "The table joins these sheets, and their titles say different things that the rows "
    "do not have, such as what is measured or its unit. Add a column with that text, "
    "and cite its cell in each sheet."
)
_LOST_GROUP = (
    "These rows are the parts of a total, and no column says of which one. Add a "
    "column with its name, such as the region of each city, and cite the cell that has "
    "it."
)

_WORD = re.compile(r"[^\W\d_]{2,}")
# They change with the name next to them, as in "de Lima" and "del Callao". "With" and
# "without" are not here, because they change what is measured.
_EMPTY_WORDS = frozenset(
    "of the in by and de del el la los las en por do da dos das em".split()
)
# What makes a unit of symbols, such as "S/", "US$", "%" or "kg/ha".
_SYMBOL = re.compile(r"[$€£¥%/]")
_PUNCTUATION = ".,;:()[]{}-–—\"'«»“”"
_NUMBER = re.compile(r"\d+(?:[.,]\d+)*")
_MIN_PREFIX = 3
_MAX_PARTS = 3
# A recipe is not trusted, and no report has so many totals inside others.
_MAX_LEVELS = 20


def check_lost_labels(book: Book, result: Result) -> Report:
    report = Report()
    sheets = {sheet.name: sheet for sheet in book.sheets}
    tables = [_Figures.read(table) for table in result.tables]
    joined = {
        number
        for number, figures in enumerate(tables)
        if _check_joined_sheets(figures, sheets, report)
    }
    without_group = _check_groups(tables, sheets, result, report)
    repeated = RepeatedLabels(sheets, result)
    for number, table in enumerate(result.tables):
        # One cause has only one doubt.
        repeated.check(
            table,
            report,
            joins_sheets=number in joined,
            has_groups=number not in without_group,
        )
    return report


@dataclass(slots=True)
class _Figures:
    """The figures of a table by place, with their rows, and which columns are labels.

    A place is in one row, except if two columns have the same figure.
    """

    table: Table
    rows: dict[Place, int]
    # The figures in each column of the file, for each column of the table.
    columns: dict[str, set[Place]]
    labels: list[str]

    @classmethod
    def read(cls, table: Table) -> "_Figures":
        rows, columns = {}, defaultdict(set)
        for (name, number), place in find_figures(table).items():
            rows[place] = number
            columns[name].add(place)
        labels = [name for name in table.columns if name not in columns]
        return cls(table, rows, columns, labels)


# Sheets with other titles


def _check_joined_sheets(
    figures: _Figures, sheets: dict[str, Sheet], report: Report
) -> bool:
    """Compare the texts over the figures of each sheet with those of the next one.

    Return whether the rows lost any of them.
    """
    found: dict[Position, str] = {}
    titles: dict[tuple[str, int], dict[Position, str]] = {}
    for places in figures.columns.values():
        by_sheet: dict[str, list[Place]] = defaultdict(list)
        for place in places:
            by_sheet[place[0]].append(place)
        if len(by_sheet) < 2:
            continue
        # In the order of the file, so the example is always the same.
        used = [name for name in sheets if name in by_sheet]
        above, said = {}, {}
        for name in used:
            first = min(row for _, (row, _) in by_sheet[name])
            if (name, first) not in titles:
                titles[name, first] = _read_titles(sheets[name], first)
            above[name] = titles[name, first]
            said[name] = _Said.read(figures, by_sheet[name])
        for one, other in zip(used, used[1:], strict=False):
            for position in _compare_titles(above[one], above[other], said, one, other):
                if position in found:
                    continue
                shown = [
                    f"{quote(f'{name}!{sheets[name].cells[position].coordinate}')} is "
                    f"{quote(above[name][position])}"
                    for name in (one, other)
                ]
                found[position] = " and ".join(shown)
    for _, text in sorted(found.items()):
        report.warn(
            _JOINED, f"Table {quote(figures.table.name)}: {text}", is_doubtful=True
        )
    return bool(found)


def _read_titles(sheet: Sheet, first_figure: int) -> dict[Position, str]:
    return {
        (row, column): cell.value
        for (row, column), cell in sheet.cells.items()
        if row < first_figure and _is_label(cell)
    }


@dataclass(frozen=True, slots=True)
class _Said:
    """What the labels of some figures say."""

    terms: set[str]
    # The ones of the name of their sheet, which can be cut, as in "Exp" for "Exports".
    in_name: set[str]

    @classmethod
    def read(cls, figures: _Figures, places: Iterable[Place]) -> "_Said":
        numbers = {figures.rows[place] for place in places}
        values = {
            (value.value, any(o.startswith(SHEET_ORIGIN) for o in value.origins))
            for number in numbers
            for name in figures.labels
            if isinstance((value := figures.table.rows[number][name]).value, str)
        }
        return cls(
            {term for text, _ in values for term in _find_terms(text)},
            {term for text, is_name in values if is_name for term in _find_terms(text)},
        )

    def has(self, term: str) -> bool:
        return term in self.terms or any(
            len(word) >= _MIN_PREFIX and term.startswith(word) for word in self.in_name
        )


def _compare_titles(
    before: dict[Position, str],
    now: dict[Position, str],
    said: dict[str, _Said],
    one: str,
    other: str,
) -> Iterator[Position]:
    """Return where two sheets say different things, and their rows do not have them."""
    in_one, in_other = set(before.values()), set(now.values())
    for position in before.keys() & now.keys():
        first, second = before[position], now[position]
        # A text that only moved is in both sheets.
        if first in in_other or second in in_one:
            continue
        terms, others = _find_terms(first), _find_terms(second)
        if not (
            all(map(said[one].has, terms - others))
            and all(map(said[other].has, others - terms))
        ):
            yield position


def _find_terms(text: str) -> set[str]:
    """Return the words and the units of a text, without accents or capital letters.

    Numbers and periods are not there. They change in every sheet, as in "Table 3" or
    "Sales 2024", and the rows can have them in another way, such as a date.
    """
    plain = unicodedata.normalize("NFKD", text.casefold())
    pieces = "".join(c for c in plain if not unicodedata.combining(c)).split()
    if find_mark(text):
        # Another check looks for the marks that the rows lost, such as "P/".
        del pieces[-1:]
    terms = set()
    for piece in pieces:
        if _SYMBOL.search(piece):
            # Without its numbers, a date such as "31/12/24" is only bars.
            terms.add(_NUMBER.sub("", piece).strip(_PUNCTUATION))
        else:
            terms.update(_WORD.findall(piece))
    return {
        term for term in terms - _EMPTY_WORDS if term.strip("/") and not is_period(term)
    }


# Parts without their group


@dataclass(frozen=True, slots=True)
class _Label:
    """The text that names a row, and how deep it is in a hierarchy."""

    text: str
    # Its column, and its indent there.
    depth: tuple[int, int]
    coordinate: str


class _Line:
    """The figures of a table that come from one column of the file."""

    def __init__(self, figures: _Figures):
        self._figures = figures
        # The row of the table for each row of the file.
        self.rows: dict[int, int] = {}
        self._counts: dict[str, Counter[CellValue]] = {}

    def has_names(self, rows: Iterable[int]) -> bool:
        """Tell whether the labels of those rows are not all the same.

        If they are, the table lost the names of the parts, and not only their group.
        """
        numbers = {self.rows[row] for row in rows}
        rows_of_table, names = self._figures.table.rows, self._figures.labels
        labels = {
            tuple(rows_of_table[n][name].value for name in names) for n in numbers
        }
        return len(labels) > 1 or len(numbers) == 1

    def has_group(self, rows: Iterable[int], origin: str) -> bool:
        """Tell whether those rows cite the name of their group, or have another one.

        It can come from another cell, if they have a label that no other row has.
        """
        numbers = {self.rows[row] for row in rows}
        labels = self._figures.labels
        table_rows = self._figures.table.rows
        if all(
            any(origin in table_rows[number][name].origins for name in labels)
            for number in numbers
        ):
            return True
        if not self._counts:
            for name in labels:
                self._counts[name] = Counter(self._read(name, self.rows.values()))
        for name, counts in self._counts.items():
            values = set(self._read(name, numbers))
            if len(values) == 1 and not is_blank(value := values.pop()):
                if counts[value] == len(numbers):
                    return True
        return False

    def _read(self, name: str, numbers: Iterable[int]) -> Iterator[CellValue]:
        return (self._figures.table.rows[number][name].value for number in numbers)


class _Rows:
    """The labels of the rows of a sheet."""

    def __init__(self, sheet: Sheet):
        self._texts: dict[int, list[Cell]] = defaultdict(list)
        for (row, _), cell in sorted(sheet.cells.items()):
            if _is_label(cell):
                self._texts[row].append(cell)

    def find(self, row: int, column: int) -> _Label | None:
        """Return the label of a figure: the last text on its left."""
        cells = [cell for cell in self._texts.get(row, ()) if cell.column < column]
        if not cells:
            return None
        cell, text = cells[-1], cells[-1].value
        spaces = len(text) - len(text.lstrip())
        depth = cell.column, cell.indent + spaces
        return _Label(" ".join(text.split()), depth, cell.coordinate)


def _check_groups(
    tables: list[_Figures], sheets: dict[str, Sheet], result: Result, report: Report
) -> set[int]:
    """Look for the totals whose parts do not say that they are together.

    Return the tables that have them.

    Only a hierarchy says that the name of the total is a label of its parts: they have
    a bigger indent, or are in the next column. "Total" is not one, and a quarter can be
    known from its months.
    """
    used = {place for figures in tables for place in figures.rows}
    parts = {
        place: total.parts
        for total in result.totals
        for place in _read_places(total.total, sheets)
        if place not in used
    }
    rows = {name: _Rows(sheets[name]) for name in {sheet for sheet, _ in parts}}
    lines = [_group_by_line(figures) for figures in tables]
    # How many totals each name has in each table, and the ones without a group.
    counts: Counter[tuple[int, str]] = Counter()
    lost: dict[tuple[int, str], list[tuple[Place, list[str]]]] = defaultdict(list)
    for total in parts:
        sheet, (row, column) = total
        name = rows[sheet].find(row, column)
        found = _find_parts(total, parts, sheets) if name else None
        if not name or not found:
            continue
        for index in range(len(tables)):
            line = lines[index].get((sheet, column))
            inside = sorted(found & line.rows.keys()) if line else []
            if not inside:
                continue
            labels = [rows[sheet].find(r, column) for r in inside]
            if any(label is None or label.depth <= name.depth for label in labels):
                continue
            if all(is_period(label.text) for label in labels):
                continue
            counts[index, name.text] += 1
            # The total of everything is not a group.
            if (
                len(inside) < len(line.rows)
                and line.has_names(inside)
                and not line.has_group(inside, f"{sheet}!{name.coordinate}")
            ):
                lost[index, name.text].append((total, [x.text for x in labels]))
    found_in = set()
    for (index, name), totals in lost.items():
        # A total with other parts than the rest of its row is not a group.
        if len(totals) * 2 > counts[index, name]:
            found_in.add(index)
            (sheet, (row, column)), labels = min(totals)
            cell = f"{get_column_letter(column)}{row}"
            report.warn(
                _LOST_GROUP,
                f"Table {quote(tables[index].table.name)}: {_list_names(labels)} are "
                f"parts of {quote(name)}, such as in {quote(f'{sheet}!{cell}')}",
                weight=len(totals),
                is_doubtful=True,
            )
    return found_in


def _group_by_line(figures: _Figures) -> dict[tuple[str, int], _Line]:
    lines: dict[tuple[str, int], _Line] = {}
    for (sheet, (row, column)), number in figures.rows.items():
        line = lines.setdefault((sheet, column), _Line(figures))
        line.rows[row] = number
    return lines


def _find_parts(
    total: Place, parts: dict[Place, tuple[str, ...]], sheets: dict[str, Sheet]
) -> set[int] | None:
    """Return the rows that a total adds up, also those of the totals inside it.

    There are none if they are not all in its column.
    """
    sheet, (_, column) = total
    seen, found, level = {total}, set(), [total]
    for _ in range(_MAX_LEVELS):
        inside = []
        for origin in (origin for place in level for origin in parts[place]):
            name, _, cells = origin.rpartition("!")
            block = Range.parse(cells)
            if name != sheet or {block.first_column, block.last_column} != {column}:
                return None
            for place in _read_places(origin, sheets):
                if place in parts and place not in seen:
                    inside.append(place)
                elif place not in parts:
                    found.add(place[1][0])
                seen.add(place)
        if not inside:
            return found
        level = inside
    return None


def _read_places(origin: str, sheets: dict[str, Sheet]) -> Iterator[Place]:
    """Return the cells with content of a range. The recipe can give a huge one."""
    sheet, _, cells = origin.rpartition("!")
    if sheet in sheets:
        for position in find_inside(Range.parse(cells), sheets[sheet].cells):
            yield sheet, position


def _list_names(names: list[str]) -> str:
    shown = [quote(name) for name in names[:_MAX_PARTS]]
    if len(names) > _MAX_PARTS:
        shown.append(f"{len(names) - _MAX_PARTS:,} more")
    if len(shown) == 1:
        return shown[0]
    return f"{', '.join(shown[:-1])} and {shown[-1]}"


def _is_label(cell: Cell) -> bool:
    return (
        cell.type is CellType.TEXT
        and not is_blank(cell.value)
        and not is_mark(cell.value)
    )
