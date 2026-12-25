"""Find what the file says about some figures, and their rows do not.

Each figure is right and cites its cell, but nobody can know what it is: the volume or
the prices, in soles or in dollars.
"""

import re
import unicodedata
from collections import defaultdict
from collections.abc import Iterable, Iterator
from dataclasses import dataclass

from xltidy._conversions import is_blank, is_mark
from xltidy._dates import is_period
from xltidy.book import Book, Cell, CellType, Sheet
from xltidy.coverage_check import Position
from xltidy.mark_check import find_mark
from xltidy.mixed_check import Place, find_figures
from xltidy.report import Report, quote
from xltidy.result import SHEET_ORIGIN, Result, Table

_JOINED = (
    "The table joins these sheets, and their titles say different things that the rows "
    "do not have, such as what is measured or its unit. Add a column with that text, "
    "and cite its cell in each sheet."
)
_WORD = re.compile(r"[^\W\d_]{2,}")
# What makes a unit of symbols, such as "S/", "US$", "%" or "kg/ha".
_SYMBOL = re.compile(r"[$€£¥%/]")
_PUNCTUATION = ".,;:()[]{}-–—\"'«»“”"
_NUMBER = re.compile(r"\d+(?:[.,]\d+)*")
_MIN_PREFIX = 3


def check_lost_labels(book: Book, result: Result) -> Report:
    report = Report()
    sheets = {sheet.name: sheet for sheet in book.sheets}
    for table in result.tables:
        _check_joined_sheets(_Figures.read(table), sheets, report)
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
) -> None:
    """Compare the texts over the figures of each sheet with those of the next one."""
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
    return {term for term in terms if term.strip("/") and not is_period(term)}


def _is_label(cell: Cell) -> bool:
    return (
        cell.type is CellType.TEXT
        and not is_blank(cell.value)
        and not is_mark(cell.value)
    )
