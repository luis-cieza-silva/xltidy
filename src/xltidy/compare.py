"""Compare the form of many Excel files, to know which are read in the same way.

The columns are found by their name and not by their letter. So a table that moved is
one change, and not hundreds of cells that are not the same.
"""

import re
from collections import Counter
from collections.abc import Iterable, Sequence
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from pathlib import Path

from xltidy._dates import find_latest_year_month, hide_periods
from xltidy.book import ReadError
from xltidy.form import Column, Form, count_shared, describe, simplify
from xltidy.read import read_book

EXTENSIONS = frozenset({".xls", ".xlsx", ".xlsm", ".xlsb", ".ods"})
# Two names of a column are the same one, written in another way.
_SAME_NAME = 0.6
# With less than this in common, the sheets are of other reports.
_SAME_REPORT = 0.3


@dataclass(slots=True)
class File:
    name: str
    type: str = ""
    forms: list[Form] = field(default_factory=list)
    # Why it was not compared.
    problem: str | None = None

    @property
    def notes(self) -> list[tuple[str, str]]:
        """Return the sheets that could not be compared well, with the reason."""
        notes = []
        for form in self.forms:
            if not form.is_table:
                notes.append(
                    (form.sheet, "It has no table: only its name is compared.")
                )
            elif not form.has_header:
                notes.append(
                    (
                        form.sheet,
                        "No header was found: only the place of its columns is "
                        "compared, so one with other content is not seen.",
                    )
                )
            elif form.has_more_tables:
                notes.append(
                    (
                        form.sheet,
                        "It has another header below: only the columns of the first "
                        "table are compared.",
                    )
                )
        return notes

    @property
    def is_partial(self) -> bool:
        """Tell whether a table was not compared whole."""
        return any(
            form.is_table and (form.has_more_tables or not form.has_header)
            for form in self.forms
        )


@dataclass(frozen=True, slots=True)
class Pair:
    before: Column
    after: Column

    @property
    def offset(self) -> int:
        return self.after.index - self.before.index


@dataclass(slots=True)
class SheetChange:
    """What is not the same in a sheet. Without changes, only the notes."""

    before: Form
    after: Form
    # Every column that is in both files, from left to right.
    pairs: list[Pair] = field(default_factory=list)
    new: list[Column] = field(default_factory=list)
    gone: list[Column] = field(default_factory=list)
    # In both, with another name.
    renamed: list[Pair] = field(default_factory=list)
    # The name changes only in capital letters, accents, punctuation or footnotes.
    restyled: list[Pair] = field(default_factory=list)
    is_other_report: bool = False
    new_rows: list[str] = field(default_factory=list)
    gone_rows: list[str] = field(default_factory=list)

    @property
    def moved(self) -> list[Pair]:
        return [pair for pair in self.pairs if pair.offset]

    @property
    def whole_move(self) -> int:
        """How many columns the whole table moved, or 0 if it did not move whole."""
        offsets = {pair.offset for pair in self.pairs}
        if self.new or self.gone or len(offsets) != 1:
            return 0
        return offsets.pop()

    @property
    def has_other_sheet_name(self) -> bool:
        return self.before.sheet != self.after.sheet

    @property
    def has_other_unit(self) -> bool:
        units = [simplify(f.unit or "") for f in (self.before, self.after)]
        return units[0] != units[1] or self.before.scale != self.after.scale

    @property
    def has_other_rows(self) -> bool:
        """Tell whether the header or the data start in another row."""
        if not self.before.is_table or not self.after.is_table:
            return False
        starts = [
            (f.header and f.header[0], f.first_data_row)
            for f in (self.before, self.after)
        ]
        return starts[0] != starts[1]

    @property
    def moves_columns(self) -> bool:
        return self.is_other_report or bool(self.new or self.gone or self.moved)

    @property
    def is_other_form(self) -> bool:
        """Tell whether the code that reads one file has to change for the other."""
        return (
            self.moves_columns
            or bool(self.renamed)
            or self.before.scale != self.after.scale
            or self.has_other_rows
        )

    @property
    def is_change(self) -> bool:
        return (
            self.is_other_form
            or bool(self.restyled)
            or self.has_other_sheet_name
            or self.has_other_unit
        )

    def find_misread(self) -> list[tuple[Column, Column]]:
        """Return the letters that now have another column, with both of them.

        A script that reads them by letter takes other figures, without an error.
        """
        now = {column.index: column for column in self.after.columns}
        same = {pair.before.index: pair.after.index for pair in self.pairs}
        return [
            (column, now[column.index])
            for column in self.before.columns
            if same.get(column.index) != column.index
            and column.index in now
            and column.exact_key != now[column.index].exact_key
        ]


@dataclass(slots=True)
class FileChange:
    before: File
    after: File
    sheets: list[SheetChange] = field(default_factory=list)
    new_sheets: list[Form] = field(default_factory=list)
    gone_sheets: list[Form] = field(default_factory=list)

    @property
    def has_other_type(self) -> bool:
        return self.before.type != self.after.type

    @property
    def has_other_order(self) -> bool:
        """Tell whether the sheets that are in both files are in another order."""
        places = [self.after.forms.index(sheet.after) for sheet in self.sheets]
        return places != sorted(places)

    @property
    def moves_columns(self) -> bool:
        return any(sheet.moves_columns for sheet in self.sheets)

    @property
    def is_other_form(self) -> bool:
        return (
            self.has_other_order
            or bool(self.new_sheets or self.gone_sheets)
            or any(sheet.is_other_form for sheet in self.sheets)
        )

    @property
    def is_change(self) -> bool:
        return (
            self.is_other_form
            or self.has_other_type
            or any(sheet.is_change for sheet in self.sheets)
        )


@dataclass(slots=True)
class Comparison:
    # In the order in which they were compared.
    files: list[File]
    # The files that are read in the same way, together.
    groups: list[list[File]]
    # Each file with the one before.
    changes: list[FileChange]
    # The files that were not compared, with the reason.
    problems: list[File]
    # The order comes from the dates, and not only from the names.
    is_by_date: bool

    @property
    def has_changes(self) -> bool:
        return any(change.is_change for change in self.changes)


def find_files(paths: Iterable[Path]) -> list[Path]:
    """Return the Excel files, with those inside each folder."""
    found = []
    for path in paths:
        inside = sorted(path.iterdir()) if path.is_dir() else [path]
        found += [
            file
            for file in inside
            # Excel leaves "~$name" while a file is open.
            if file.is_file()
            and not file.name.startswith(("~$", "."))
            and (not path.is_dir() or file.suffix.lower() in EXTENSIONS)
        ]
    return list(dict.fromkeys(found))


def compare_files(paths: Sequence[Path]) -> Comparison:
    names = Counter(path.name for path in paths)
    files, problems, order = [], [], {}
    for path in paths:
        name = path.name if names[path.name] == 1 else str(path)
        file = _read(path, name)
        if file.problem:
            problems.append(file)
            continue
        files.append(file)
        order[name] = _find_date(path.stem, file)
    is_by_date = all(order.values())
    files.sort(key=lambda f: (order[f.name] if is_by_date else (), _split(f.name)))

    changes = [
        compare_two(before, after)
        for before, after in zip(files, files[1:], strict=False)
    ]
    return Comparison(files, _group(files, changes), changes, problems, is_by_date)


def _group(files: list[File], changes: list[FileChange]) -> list[list[File]]:
    """Put together the files with the same form, also if others are between them.

    It uses the same rule as the changes, so they never say the opposite.
    """
    if not files:
        return []
    current = [files[0]]
    groups = [current]
    for change in changes:
        if change.is_other_form:
            others = [group for group in groups if group is not current]
            current = next((g for g in others if _is_same(g[-1], change.after)), [])
            if not current:
                groups.append(current)
        current.append(change.after)
    return groups


def _is_same(before: File, after: File) -> bool:
    # Without the same names in the same places, there is no need to compare more.
    places = [
        [[(column.index, column.key) for column in form.columns] for form in file.forms]
        for file in (before, after)
    ]
    return places[0] == places[1] and not compare_two(before, after).is_other_form


def _read(path: Path, name: str) -> File:
    try:
        book = read_book(path)
    except (ReadError, OSError) as error:
        return File(name, problem=str(error))
    forms = [form for sheet in book.sheets if (form := describe(sheet))]
    file = File(name, str(book.file_type), forms)
    if not forms:
        file.problem = "It has no cells with content."
    elif not any(form.has_header for form in forms):
        file.problem = "No header was found, so its columns have no name to compare."
    return file


def _find_date(stem: str, file: File) -> tuple[int, int] | None:
    """Return the year and the month of a file: from its name, and then its titles."""
    named = find_latest_year_month(stem.replace("_", " "))
    if named and named[1]:
        return named
    texts = [title for form in file.forms for title in form.titles]
    texts += [n for form in file.forms for c in form.columns for n in c.names[:1]]
    dates = [date for text in texts if (date := find_latest_year_month(text))]
    if named:
        # A title can also name other years, so the name of the file decides.
        months = [month for year, month in dates if year == named[0]]
        return named[0], max(months, default=0)
    return max(dates, default=None)


def _split(name: str) -> list[tuple[int, str]]:
    """Return a key to put "file 2" before "file 10"."""
    parts = re.split(r"(\d+)", name.casefold())
    return [(int(part), "") if part.isdigit() else (-1, part) for part in parts]


def compare_two(before: File, after: File) -> FileChange:
    change = FileChange(before, after)
    pairs, change.gone_sheets, change.new_sheets = _pair_sheets(
        before.forms, after.forms
    )
    change.sheets = [compare_forms(a, b) for a, b in pairs]
    return change


def _pair_sheets(
    before: list[Form], after: list[Form]
) -> tuple[list[tuple[Form, Form]], list[Form], list[Form]]:
    """Find the same sheet in both files, by what it has. Its name can change."""
    if len(before) == len(after) == 1:
        return [(before[0], after[0])], [], []
    options = [
        (_score(a, b), i, j) for i, a in enumerate(before) for j, b in enumerate(after)
    ]
    found: dict[int, int] = {}
    # The most alike first, and those in the same place if they are equally so.
    for score, i, j in sorted(options, key=lambda o: (-o[0], abs(o[1] - o[2]), o[1:])):
        if score >= _SAME_REPORT and i not in found and j not in found.values():
            found[i] = j
    pairs = [(before[i], after[j]) for i, j in sorted(found.items())]
    gone = [form for i, form in enumerate(before) if i not in found]
    new = [form for j, form in enumerate(after) if j not in found.values()]
    return pairs, gone, new


def _score(a: Form, b: Form) -> float:
    columns = count_shared((c.key for c in a.columns), (c.key for c in b.columns))
    rows = count_shared(a.row_labels, b.row_labels)
    title = count_shared(
        *(" ".join(map(simplify, form.titles)).split() for form in (a, b))
    )
    has_same_name = simplify(a.sheet) == simplify(b.sheet)
    # The sheets of a book can have the same columns, and then the rows say which is it.
    return columns * 0.4 + rows * 0.3 + title * 0.15 + has_same_name * 0.15


def compare_forms(before: Form, after: Form) -> SheetChange:
    change = SheetChange(before, after)
    if not before.is_table and not after.is_table:
        return change
    pairs = _align(before.columns, after.columns)
    total = max(len(before.columns), len(after.columns))
    if len(pairs) < total * _SAME_REPORT:
        change.is_other_report = True
        return change
    paired_before = {pair.before.index for pair in pairs}
    paired_after = {pair.after.index for pair in pairs}
    gone = [c for c in before.columns if c.index not in paired_before]
    new = [c for c in after.columns if c.index not in paired_after]
    # A column that goes to the other side of others is not new.
    for column in list(gone):
        same = [c for c in new if c.exact_key == column.exact_key and c.names]
        same = same or [c for c in new if c.key == column.key and c.names]
        if same:
            # The same name can be in several columns: the one in its place is it.
            found = next((c for c in same if c.index == column.index), same[0])
            pairs.append(Pair(column, found))
            gone.remove(column)
            new.remove(found)
    change.pairs = sorted(pairs, key=lambda pair: pair.after.index)
    change.new, change.gone = new, gone
    for pair in change.pairs:
        if pair.before.key != pair.after.key:
            change.renamed.append(pair)
        elif _write(pair.before) != _write(pair.after):
            change.restyled.append(pair)
    labels = before.row_labels, after.row_labels
    change.new_rows = [labels[1][key] for key in labels[1] if key not in labels[0]]
    change.gone_rows = [labels[0][key] for key in labels[0] if key not in labels[1]]
    return change


def _write(column: Column) -> str:
    """Return the name with its capital letters, but not how its lines are divided."""
    text = " ".join(column.names)
    if "#" in hide_periods(text):
        # Which period it is changes every time.
        return ""
    return text


def _align(before: list[Column], after: list[Column]) -> list[Pair]:
    """Pair the columns with the same name, and then those with a similar one."""
    if _have_other_periods(before, after):
        keys = [[column.exact_key for column in columns] for columns in (before, after)]
    else:
        keys = [[column.key for column in columns] for columns in (before, after)]
    known = [set(some) - {""} for some in keys]
    pairs = []
    matcher = SequenceMatcher(None, *keys, autojunk=False)
    for kind, i, end_i, j, end_j in matcher.get_opcodes():
        some, others = before[i:end_i], after[j:end_j]
        if kind == "equal":
            pairs += map(Pair, some, others)
        elif kind == "replace":
            # A name that is in another place of the other file is a column that moved.
            some = [
                c
                for c, key in zip(some, keys[0][i:end_i], strict=True)
                if key not in known[1]
            ]
            others = [
                c
                for c, key in zip(others, keys[1][j:end_j], strict=True)
                if key not in known[0]
            ]
            pairs += _align_similar(some, others)
    return pairs


def _have_other_periods(before: list[Column], after: list[Column]) -> bool:
    """Tell whether a period is new, is gone or is in another order.

    A table that has the last five years, each time others, is always the same form.
    """
    periods = [
        [column.exact_key for column in columns if column.key != column.exact_key]
        for columns in (before, after)
    ]
    shared = set(periods[0]) & set(periods[1])
    if len(shared) * 2 < min(map(len, periods)) or not shared:
        return False
    orders = [[key for key in keys if key in shared] for keys in periods]
    return len(periods[0]) != len(periods[1]) or orders[0] != orders[1]


def _align_similar(before: list[Column], after: list[Column]) -> list[Pair]:
    """Pair the columns whose names are most alike, and those left between them.

    If as many are left in both files, in the same place, they have another name.
    """
    similar = _find_most_similar(before, after)
    places = [(-1, -1)]
    places += [(before.index(p.before), after.index(p.after)) for p in similar]
    places.append((len(before), len(after)))
    pairs = list(similar)
    for (i, j), (end_i, end_j) in zip(places, places[1:], strict=False):
        some, others = before[i + 1 : end_i], after[j + 1 : end_j]
        if len(some) == len(others):
            pairs += map(Pair, some, others)
    return pairs


def _find_most_similar(before: list[Column], after: list[Column]) -> list[Pair]:
    """Return the pairs with the most alike names, without crossing them."""
    width = len(after) + 1
    # The best score with the first columns of each list, and the pairs that give it.
    best: list[tuple[float, tuple]] = [(0.0, ())] * width
    for some in before:
        row: list[tuple[float, tuple]] = [(0.0, ())]
        for j, other in enumerate(after, start=1):
            options = [best[j], row[j - 1]]
            if (score := _measure_likeness(some, other)) >= _SAME_NAME:
                total, pairs = best[j - 1]
                options.append((total + score, (pairs, Pair(some, other))))
            row.append(max(options, key=lambda option: option[0]))
        best = row
    found, chain = [], best[-1][1]
    while chain:
        chain, pair = chain
        found.append(pair)
    return found[::-1]


def _measure_likeness(a: Column, b: Column) -> float:
    """Compare two names, from 0 to 1. Below _SAME_NAME, they are other columns."""
    if not a.names or not b.names:
        return 0.0
    if not a.group or not b.group:
        return count_shared(a.key.split(), b.key.split())
    if simplify(a.names[-1]) != simplify(b.names[-1]):
        # "Amount" and "Number" of the same thing are two columns.
        return 0.0
    # "Taxes › Real estate" and "Taxes › Other" share the start, and are not the same.
    nearest = count_shared(*(simplify(column.group[-1]).split() for column in (a, b)))
    if nearest < _SAME_NAME:
        return 0.0
    return count_shared(*(simplify(" ".join(c.group)).split() for c in (a, b)))
