"""Compare each value with the cells it cites, in the original file.

This runs outside the container: a recipe is not trusted to check itself. It cannot
tell whether a value is under the right label, such as the figure of another region.
"""

from collections.abc import Mapping
from dataclasses import dataclass, field, replace

from xltidy._conversions import Match, Source, find_match, is_blank, is_mark
from xltidy._units import (
    find_scale,
    find_scale_of_name,
    find_unit_scale,
    is_title_with_unit,
    is_unit_of,
)
from xltidy.book import Book, CellType, Range, Sheet
from xltidy.fillers import filler_origins
from xltidy.mark_check import check_marks
from xltidy.report import Report, quote
from xltidy.result import FILE_ORIGIN, SHEET_ORIGIN, Correction, Result, Value

CHECK_NAME = "Every value is in the cells it cites"

_MISSING = "The value cites something that is not in the file."
_EMPTY = "The value cites an empty cell."
_DIFFERENT = "The value is not in the cells it cites."
_DROPPED = "The value is empty, but its cell has content."
_CONTRADICTED = "The rest of the column shows that the value was misread."

_COVERED = "The value is empty, but a merged range gives it a content."
_IGNORED_TEXT = "The value is empty, but its cell has a text."
_MISSING_DATA = (
    "The value is empty, because its cell has a number that may stand for missing data."
)
_AMBIGUOUS_NUMBER = 'The number can be read in two ways, as "1.234".'
_AMBIGUOUS_DATE = "The day and the month can be swapped."
_PARENTHESES = "A number in parentheses was read as positive."
_LOST_ZEROS = "The code lost the zeros on its left."
_SAVED = (
    "Excel shows these numbers {}, and the table has them as they are saved. A unit "
    'such as "thousands" in the title may not apply. Check the unit, and that '
    "the table says it."
)
_WRONG_UNIT = (
    "The unit is wrong. Excel shows these numbers {}, and the unit of the file is for "
    "what it shows. The table has the numbers as they are saved, so take the scale out "
    'of the unit: "dollars", and not "thousands of dollars".'
)
_SHOWN = (
    "The table has these numbers {}, as Excel shows them. Use the number that the file "
    "saves, with its own unit."
)
_LOST_SCALE = (
    "The unit is wrong. The table has these numbers {}, as Excel shows them, but its "
    'unit does not say "thousands", or the scale that the file has. Use the number '
    "that the file saves, with that unit."
)
_CORRECTED = (
    "The recipe corrects damaged characters in these texts. Check that they are right."
)
_MIXED = "The column mixes numbers as they are saved and as Excel shows them."

_OPPOSITE = {".": ",", ",": ".", "day": "month", "month": "day"}


class _BadOrigin(Exception):
    """The origin does not lead to any content."""


@dataclass(slots=True)
class _Place:
    """Where a value is in the tables, to describe it only if there is a problem."""

    table: str
    row: int
    column: str
    value: Value
    # The whole row, for the unit of the value.
    values: Mapping[str, Value]

    def describe(self, detail: str) -> str:
        origins = ", ".join(self.value.origins[:3])
        if len(self.value.origins) > 3:
            origins += ", ..."
        return (
            f"Table {quote(self.table)}, row {self.row:,}, column {quote(self.column)}:"
            f" {_describe_content(self.value.value)} cites {quote(origins)}{detail}"
        )


@dataclass(slots=True)
class _Column:
    """What the values of a column say together."""

    readings: set[str] = field(default_factory=set)
    ambiguous: list[tuple[_Place, str, str]] = field(default_factory=list)
    # With what Excel does to each number, such as "divided by 1,000".
    saved: list[tuple[_Place, str, str]] = field(default_factory=list)
    wrong_unit: list[tuple[_Place, str, str]] = field(default_factory=list)
    lost_scale: list[tuple[_Place, str, str]] = field(default_factory=list)
    # How many of the saved ones say their unit, without the scale of the file.
    with_unit: int = 0
    # The file says the unit of one of the others, and the table does not.
    lost_unit: bool = False
    shown: list[tuple[_Place, str, str]] = field(default_factory=list)


def check_origins(book: Book, result: Result) -> Report:
    report = Report()
    finder = _Finder(book, result.corrections)
    for table in result.tables:
        for name in table.columns:
            column = _Column()
            for number, row in enumerate(table.rows, start=1):
                place = _Place(table.name, number, name, row[name], row)
                _check_value(place, finder, column, report)
            _check_column(column, report)
    if report.passed:
        # A value that is not in its cells says nothing about their marks.
        report.add(check_marks(result, lambda o: finder.find(o)[0].content))
    outcome = f"Passed: {result.count_values():,} values"
    report.checks[CHECK_NAME] = outcome if report.passed else "Failed"
    return report


def _check_value(
    place: _Place, finder: "_Finder", column: _Column, report: Report
) -> None:
    value = place.value.value
    if is_blank(value):
        _check_empty(place, finder, report)
        return
    sources = []
    for origin in place.value.origins:
        try:
            source, kind = finder.find(origin)
        except _BadOrigin as error:
            report.fail(_MISSING, place.describe(f". {error}"))
            return
        if kind is CellType.NOT_CALCULATED:
            detail = ", a formula whose result is not in the file"
            report.fail(_DIFFERENT, place.describe(detail))
            return
        if is_blank(source.content):
            anchor = finder.find_merged(origin)
            hint = (
                f". The merged range has its content in {anchor[0]}" if anchor else ""
            )
            report.fail(_EMPTY, place.describe(hint))
            return
        sources.append(source)

    match = find_match(value, sources)
    detail = ", which has " + ", ".join(
        _describe_content(source.content) for source in sources[:3]
    )
    if match is None and isinstance(value, str):
        match = find_match(value, [finder.correct(source) for source in sources])
        # The same cell can be in many rows.
        key = (value, place.value.origins)
        if match and key not in finder.corrected:
            finder.corrected.add(key)
            report.warn(_CORRECTED, place.describe(detail))
    if match is None:
        report.fail(_DIFFERENT, place.describe(detail + finder.suggest(place.value)))
        return
    if match.lost_zeros:
        report.warn(_LOST_ZEROS, place.describe(detail))
    if match.ignores_parentheses:
        report.warn(_PARENTHESES, place.describe(detail))
    _remember(match, place, detail, column, finder)


def _check_empty(place: _Place, finder: "_Finder", report: Report) -> None:
    for origin in place.value.origins:
        try:
            source, kind = finder.find(origin)
        except _BadOrigin as error:
            report.fail(_MISSING, place.describe(f". {error}"))
            return
        if origin.startswith((FILE_ORIGIN, SHEET_ORIGIN)):
            continue  # The file has no cell for it, such as the city of a region.
        content = source.content
        detail = f", which has {_describe_content(content)}"
        if kind is CellType.NOT_CALCULATED:
            detail = ", a formula whose result is not in the file"
            report.warn(_IGNORED_TEXT, place.describe(detail))
        elif is_blank(content):
            if anchor := finder.find_merged(origin):
                where, covered = anchor
                detail = f". {where} has {_describe_content(covered)}"
                report.warn(_COVERED, place.describe(detail))
        elif is_mark(content):
            continue
        elif isinstance(content, str) and not any(c.isdigit() for c in content):
            report.warn(_IGNORED_TEXT, place.describe(detail))
        elif origin in finder.fillers:
            report.warn(_MISSING_DATA, place.describe(detail))
        else:
            report.fail(_DROPPED, place.describe(detail))
            return


def _remember(
    match: Match, place: _Place, detail: str, column: _Column, finder: "_Finder"
) -> None:
    if match.reading and match.is_ambiguous:
        column.ambiguous.append((place, match.reading, detail))
    elif match.reading:
        column.readings.add(match.reading)
    if match.scale == "saved":
        column.saved.append((place, detail, match.change))
        if unit := _find_wrong_unit(place, match.divisor):
            detail += f". Its unit is {unit}"
            column.wrong_unit.append((place, detail, match.change))
        elif _has_right_unit(place, match.divisor, finder):
            column.with_unit += 1
        elif not column.lost_unit:
            column.lost_unit = _has_lost_unit(place, match.divisor, finder)
    elif match.scale == "shown":
        column.shown.append((place, detail, match.change))
        if (
            not _find_wrong_unit(place, match.divisor)
            and find_scale_of_name(place.table) != match.divisor
            and _has_right_unit(place, match.divisor, finder)
        ):
            column.lost_scale.append((place, detail, match.change))


def _find_wrong_unit(place: _Place, divisor: int) -> str | None:
    """Return the text that gives to a number the unit of the one that Excel shows.

    That unit is wrong for the number that the file saves. Both must have the same
    scale: with another one, xltidy cannot be sure.
    """
    if divisor == 1:
        return None
    if find_scale_of_name(place.column) == divisor:
        return f"in the name of the column, {quote(place.column)}"
    texts = [v for v in place.values.values() if isinstance(v.value, str) and v.value]
    for text in texts:
        # A title can be a label if another value takes the right unit from it.
        if find_scale(text.value) == divisor and not any(
            set(other.origins) & set(text.origins)
            and is_title_with_unit(text.value, other.value)
            for other in texts
        ):
            return quote(text.value)
    return None


def _has_right_unit(place: _Place, divisor: int, finder: "_Finder") -> bool:
    """Tell whether the unit of the table is the one of the file without its scale.

    It is right for a saved number, and wrong for the one that Excel shows.

    It can be a text of the row, or in the name of the column, as in `sales_soles`.
    """
    for other in place.values.values():
        if isinstance(other.value, str) and other.value and other is not place.value:
            for origin in other.origins:
                text = finder.find(origin)[0].content
                if (
                    isinstance(text, str)
                    and find_scale(text) == divisor
                    and is_unit_of(other.value, text)
                ):
                    return True
    words = [word for word in place.column.split("_") if len(word) > 2]
    return any(
        is_unit_of(word, text)
        for text in finder.find_units(place.value, divisor)
        for word in words
    )


def _has_lost_unit(place: _Place, divisor: int, finder: "_Finder") -> bool:
    """Tell whether the file says the unit of a saved number, and the table does not.

    Here any label or name is enough, although nobody can know that it is of this value.
    """
    texts = finder.find_units(place.value, divisor)
    if not any(map(find_unit_scale, texts)):
        return False
    names = [place.table, *place.values]
    said = {word for name in names for word in name.split("_") if len(word) > 2}
    said |= {v.value for v in place.values.values() if isinstance(v.value, str)}
    return not any(is_unit_of(unit, text) for unit in said for text in texts)


def _check_column(column: _Column, report: Report) -> None:
    for place, detail, change in column.wrong_unit:
        report.fail(_WRONG_UNIT.format(change), place.describe(detail))
    for place, reading, detail in column.ambiguous:
        is_date = reading in ("day", "month")
        same, opposite = reading in column.readings, _OPPOSITE[reading]
        if opposite not in column.readings:
            if not same:
                message = _AMBIGUOUS_DATE if is_date else _AMBIGUOUS_NUMBER
                report.warn(message, place.describe(detail))
        elif same:
            message = _AMBIGUOUS_DATE if is_date else _AMBIGUOUS_NUMBER
            report.warn(message, place.describe(detail))
        else:
            report.fail(_CONTRADICTED, place.describe(detail))
    for place, detail, change in column.lost_scale:
        report.fail(_LOST_SCALE.format(change), place.describe(detail))
    if column.wrong_unit or column.lost_scale:
        return  # The other messages about the unit would say less.
    if column.saved and column.shown:
        for place, detail, *_ in (column.saved[0], column.shown[0]):
            report.warn(_MIXED, place.describe(detail))
    else:
        # If all of them say it, the recipe already took the scale out of the unit.
        doubtful = [] if column.with_unit == len(column.saved) else column.saved
        for place, detail, change in doubtful:
            report.warn(
                _SAVED.format(change),
                place.describe(detail),
                is_doubtful=column.lost_unit,
            )
        for place, detail, change in column.shown:
            # A percentage is usually written as 25 and not as 0.25.
            if change.startswith("divided"):
                report.warn(_SHOWN.format(change), place.describe(detail))


class _Finder:
    """Find what an origin cites, reading each sheet only once."""

    def __init__(self, book: Book, corrections: list[Correction]):
        self._book = book
        self._corrections = corrections
        self.corrected: set[tuple[str, tuple[str, ...]]] = set()
        self._sheets = {sheet.name: sheet for sheet in book.sheets}
        self._used = {sheet.name: sheet.used_range for sheet in book.sheets}
        self.fillers = filler_origins(book)
        self._found: dict[str, tuple[Source, CellType | None]] = {}
        self._units: dict[tuple[str, int], list[str]] = {}
        self._texts: dict[tuple[str, int], dict[str, list[str]]] = {}

    def find(self, origin: str) -> tuple[Source, CellType | None]:
        if origin not in self._found:
            self._found[origin] = self._find(origin)
        return self._found[origin]

    def find_units(self, value: Value, divisor: int) -> list[str]:
        """Return the texts with that scale in the sheets of a value, as a title."""
        sheets = {origin.rpartition("!")[0] for origin in value.origins}
        return [text for sheet in sheets for text in self._find_units(sheet, divisor)]

    def _find_units(self, sheet: str, divisor: int) -> list[str]:
        if (sheet, divisor) not in self._units:
            texts = {
                cell.value: None
                for cell in self._get_sheet(sheet).cells.values()
                if isinstance(cell.value, str) and find_scale(cell.value) == divisor
            }
            self._units[sheet, divisor] = list(texts)
        return self._units[sheet, divisor]

    def suggest(self, value: Value) -> str:
        """Say which cell of the same column has the text of a value, if only one does.

        This is only for texts. The same number can be in a cell that has nothing to do
        with it, and citing that one would hide a wrong figure.
        """
        text, origins = value.value, value.origins
        is_cell = not origins[0].startswith((FILE_ORIGIN, SHEET_ORIGIN))
        if not isinstance(text, str) or len(origins) != 1 or not is_cell:
            return ""
        sheet, _, column = self._locate(origins[0])
        if (sheet.name, column) not in self._texts:
            found = self._texts[sheet.name, column] = {}
            for (_, number), cell in sheet.cells.items():
                if number == column and isinstance(cell.value, str):
                    found.setdefault(_simplify(cell.value), []).append(cell.coordinate)
        cells = self._texts[sheet.name, column].get(_simplify(text), [])
        return f". {quote(text)} is in {cells[0]}" if len(cells) == 1 else ""

    def correct(self, source: Source) -> Source:
        """Apply the corrections that the recipe declares to a text."""
        text = source.content
        if not isinstance(text, str):
            return source
        for correction in self._corrections:
            text = correction.apply(text)
        return replace(source, content=text)

    def _find(self, origin: str) -> tuple[Source, CellType | None]:
        if origin.startswith(FILE_ORIGIN):
            if origin.removeprefix(FILE_ORIGIN) != self._book.name:
                raise _BadOrigin(f"The file is {quote(self._book.name)}.")
            return Source(self._book.name), None
        if origin.startswith(SHEET_ORIGIN):
            sheet = self._get_sheet(origin.removeprefix(SHEET_ORIGIN))
            return Source(sheet.name), None
        sheet, row, column = self._locate(origin)
        used = self._used[sheet.name]
        if used is None or (row, column) not in used:
            where = f"{used}" if used else "nothing"
            raise _BadOrigin(f"The sheet only uses {where}.")
        cell = sheet.cells.get((row, column))
        if cell is None:
            return Source(None), None
        return Source(cell.value, cell.number_format), cell.type

    def find_merged(self, origin: str) -> tuple[str, object] | None:
        """Return the first cell of the merged range over an empty cell."""
        if origin.startswith((FILE_ORIGIN, SHEET_ORIGIN)):
            return None
        sheet, row, column = self._locate(origin)
        for block in sheet.merged:
            if (row, column) in block:
                first = sheet.cells.get((block.first_row, block.first_column))
                if first is None or is_blank(first.value):
                    return None
                return first.coordinate, first.value
        return None

    def _locate(self, origin: str) -> tuple[Sheet, int, int]:
        name, _, coordinate = origin.rpartition("!")
        cell = Range.parse(coordinate)
        return self._get_sheet(name), cell.first_row, cell.first_column

    def _get_sheet(self, name: str) -> Sheet:
        if name not in self._sheets:
            raise _BadOrigin(f"There is no sheet {quote(name)}.")
        return self._sheets[name]


def _simplify(text: str) -> str:
    return " ".join(text.split()).casefold()


def _describe_content(content: object) -> str:
    if content is None:
        return "an empty value"
    return quote(content)
