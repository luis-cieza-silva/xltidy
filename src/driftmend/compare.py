"""Compare the form of many Excel files, to know which are read in the same way."""

import re
from collections import Counter
from collections.abc import Iterable, Sequence
from dataclasses import dataclass, field
from difflib import SequenceMatcher
from enum import StrEnum
from pathlib import Path

from driftmend._dates import find_latest_year_month, hide_periods
from driftmend._units import find_scale
from driftmend.book import ReadError
from driftmend.form import (
    Column,
    Form,
    count_shared,
    describe,
    simplify,
    simplify_exactly,
)
from driftmend.read import read_book

EXTENSIONS = frozenset({".xls", ".xlsx", ".xlsm", ".xlsb", ".ods"})
# Above this likeness, it is the same name written in another way.
_SAME_NAME = 0.6
# Below this, the sheets are of other reports.
_SAME_REPORT = 0.3
# With fewer texts, two columns can match by chance.
_ENOUGH_TEXTS = 4
# Same content from the first one up, other content below the second.
_SAME_TEXTS = 0.8
_OTHER_TEXTS = 0.3
_PERCENT = re.compile(r"(?i)%|per ?cent|por ?cient|porcent")


@dataclass(slots=True)
class File:
    name: str
    type: str = ""
    forms: list[Form] = field(default_factory=list)
    problem: str | None = None

    @property
    def notes(self) -> list[tuple[str, str]]:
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
        return any(
            form.is_table and (form.has_more_tables or not form.has_header)
            for form in self.forms
        )


class Doubt(StrEnum):
    OTHER_PERIOD = "The name has another period"
    OTHER_NAME = "The name is another one, and the content does not say if it is it"
    OTHER_WORDS = (
        "The texts are the same, but the name is not a short form of the other"
    )
    OTHER_TEXTS = "The texts are other ones"
    SEVERAL = "Other new columns have the same texts too"
    REPEATED = "The name is in several columns, and not in as many as before"


@dataclass(frozen=True, slots=True)
class Shared:
    count: int
    total: int

    @property
    def part(self) -> float:
        return self.count / self.total


@dataclass(frozen=True, slots=True)
class Pair:
    before: Column
    after: Column
    # None if it is surely the same column.
    doubt: Doubt | None = None
    # None if there are too few texts to compare.
    texts: Shared | None = None

    @property
    def is_sure(self) -> bool:
        return self.doubt is None

    @property
    def offset(self) -> int:
        return self.after.index - self.before.index


@dataclass(slots=True)
class SheetChange:
    before: Form
    after: Form
    pairs: list[Pair] = field(default_factory=list)
    new: list[Column] = field(default_factory=list)
    gone: list[Column] = field(default_factory=list)
    renamed: list[Pair] = field(default_factory=list)
    # Only case, accents, punctuation, spaces or footnotes.
    restyled: list[Pair] = field(default_factory=list)
    # A gone column and the new ones with its texts.
    candidates: list[tuple[Column, list[Column]]] = field(default_factory=list)
    is_other_report: bool = False
    new_rows: list[str] = field(default_factory=list)
    gone_rows: list[str] = field(default_factory=list)

    @property
    def refilled(self) -> list[Pair]:
        return [
            pair
            for pair in self.find_doubtful(Doubt.OTHER_TEXTS)
            if pair.before.key == pair.after.key
        ]

    def find_doubtful(self, doubt: Doubt) -> list[Pair]:
        return [pair for pair in self.pairs if pair.doubt is doubt]

    @property
    def moved(self) -> list[Pair]:
        return [pair for pair in self.pairs if pair.offset]

    @property
    def whole_move(self) -> int:
        offsets = {pair.offset for pair in self.pairs}
        if self.new or self.gone or len(offsets) != 1:
            return 0
        return offsets.pop()

    @property
    def damaged(self) -> dict[tuple[int, int], str]:
        known = set(self.before.damaged.values())
        return {
            place: text
            for place, text in self.after.damaged.items()
            if text not in known
        }

    @property
    def has_other_sheet_name(self) -> bool:
        return self.before.sheet != self.after.sheet

    @property
    def has_other_unit(self) -> bool:
        units = [simplify(f.unit or "") for f in (self.before, self.after)]
        return units[0] != units[1] or self.before.scale != self.after.scale

    @property
    def has_other_rows(self) -> bool:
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
            or bool(self.restyled or self.refilled or self.damaged)
            or self.has_other_sheet_name
            or self.has_other_unit
        )

    def find_misread(self) -> list[tuple[Column, Column]]:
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
    def likeness(self) -> float:
        alone = [*self.new_sheets, *self.gone_sheets]
        total = sum(len(form.columns) for form in alone)
        same = 0
        for sheet in self.sheets:
            total += max(len(f.columns) for f in (sheet.before, sheet.after))
            same += sum(pair.before.key == pair.after.key for pair in sheet.pairs)
        return same / total if total else 1.0

    @property
    def has_other_order(self) -> bool:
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
    files: list[File]
    groups: list[list[File]]
    changes: list[FileChange]
    problems: list[File]
    is_by_date: bool

    @property
    def has_changes(self) -> bool:
        return any(change.is_change for change in self.changes)


def find_files(paths: Iterable[Path]) -> list[Path]:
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
        file = read_file(path, name)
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


def compare_pair(before: Path, after: Path) -> FileChange:
    files = [read_file(path, path.name) for path in (before, after)]
    return compare_two(*files)


def _group(files: list[File], changes: list[FileChange]) -> list[list[File]]:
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
    places = [
        [[(column.index, column.key) for column in form.columns] for form in file.forms]
        for file in (before, after)
    ]
    return places[0] == places[1] and not compare_two(before, after).is_other_form


def read_file(path: Path, name: str) -> File:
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
    named = find_latest_year_month(stem.replace("_", " "))
    if named and named[1]:
        return named
    texts = [title for form in file.forms for title in form.titles]
    texts += [n for form in file.forms for c in form.columns for n in c.names[:1]]
    dates = [date for text in texts if (date := find_latest_year_month(text))]
    if named:
        months = [month for year, month in dates if year == named[0]]
        return named[0], max(months, default=0)
    return max(dates, default=None)


def _split(name: str) -> list[tuple[int, str]]:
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
    if len(before) == len(after) == 1:
        return [(before[0], after[0])], [], []
    options = [
        (_score(a, b), i, j) for i, a in enumerate(before) for j, b in enumerate(after)
    ]
    found: dict[int, int] = {}
    for score, i, j in sorted(options, key=lambda o: (-o[0], abs(o[1] - o[2]), o[1:])):
        if score >= _SAME_REPORT and i not in found and j not in found.values():
            found[i] = j
    pairs = [(before[i], after[j]) for i, j in sorted(found.items())]
    gone = [form for i, form in enumerate(before) if i not in found]
    new = [form for j, form in enumerate(after) if j not in found.values()]
    return pairs, gone, new


def _score(a: Form, b: Form) -> float:
    has_same_name = simplify(a.sheet) == simplify(b.sheet)
    return count_shared(a.words, b.words) * 0.85 + has_same_name * 0.15


def compare_forms(before: Form, after: Form) -> SheetChange:
    change = SheetChange(before, after)
    if not before.is_table and not after.is_table:
        return change
    pairs = _align(before.columns, after.columns)
    pairs = [pair for pair in pairs if not _is_replaced(pair, before, after)]
    paired_before = {pair.before.index for pair in pairs}
    paired_after = {pair.after.index for pair in pairs}
    gone = [c for c in before.columns if c.index not in paired_before]
    new = [c for c in after.columns if c.index not in paired_after]
    for column in list(gone):
        same = [c for c in new if c.exact_key == column.exact_key and c.names]
        same = same or [c for c in new if c.key == column.key and c.names]
        if same:
            found = next((c for c in same if c.index == column.index), same[0])
            pairs.append(Pair(column, found))
            gone.remove(column)
            new.remove(found)
    pairs += _pair_by_texts(before, after, gone, new)
    total = min(len(before.columns), len(after.columns))
    if len(pairs) < total * _SAME_REPORT:
        change.is_other_report = True
        return change
    pairs = _judge(pairs, before, after)
    change.pairs = sorted(pairs, key=lambda pair: pair.after.index)
    change.new, change.gone = new, gone
    others = [
        *new,
        *(p.after for p in pairs if p.before.key != p.after.key and not p.is_sure),
    ]
    others.sort(key=lambda column: column.index)
    change.candidates = [
        (column, same)
        for column in gone
        if (same := _find_same_texts(column, others, before, after))
    ]
    for pair in change.pairs:
        if pair.before.key != pair.after.key:
            change.renamed.append(pair)
        elif _write(pair.before) != _write(pair.after) or (
            pair.before.names == pair.after.names
            and pair.before.written != pair.after.written
        ):
            change.restyled.append(pair)
    labels = before.row_labels, after.row_labels
    change.new_rows = [labels[1][key] for key in labels[1] if key not in labels[0]]
    change.gone_rows = [labels[0][key] for key in labels[0] if key not in labels[1]]
    return change


def _is_replaced(pair: Pair, before: Form, after: Form) -> bool:
    if pair.before.key == pair.after.key:
        return False
    texts = _compare_texts(pair, before, after)
    return (
        texts is not None
        and texts.part < _OTHER_TEXTS
        and _measure_likeness(pair.before, pair.after) < _SAME_NAME
    )


def _pair_by_texts(
    before: Form, after: Form, gone: list[Column], new: list[Column]
) -> list[Pair]:
    pairs = []
    for column in list(gone):
        same = _find_same_texts(column, new, before, after)
        if len(same) == 1 and _is_short_form(column, same[0]):
            pairs.append(Pair(column, same[0]))
            gone.remove(column)
            new.remove(same[0])
    return pairs


def _find_same_texts(
    column: Column, others: list[Column], before: Form, after: Form
) -> list[Column]:
    return [
        other
        for other in others
        if (shared := _compare_texts(Pair(column, other), before, after))
        and shared.part >= _SAME_TEXTS
    ]


def _compare_texts(pair: Pair, before: Form, after: Form) -> Shared | None:
    some = before.texts.get(pair.before.index, frozenset())
    others = after.texts.get(pair.after.index, frozenset())
    if min(len(some), len(others)) < _ENOUGH_TEXTS:
        return None
    return Shared(len(some & others), max(len(some), len(others)))


def _judge(pairs: list[Pair], before: Form, after: Form) -> list[Pair]:
    known = {column.key for column in before.columns}
    others = [column for column in after.columns if column.key not in known]
    counts = [
        Counter(column.exact_key for column in form.columns) for form in (before, after)
    ]
    judged = []
    for pair in pairs:
        texts = _compare_texts(pair, before, after)
        name = pair.before.exact_key
        doubt = None
        if texts and texts.part < _OTHER_TEXTS:
            doubt = Doubt.OTHER_TEXTS
        elif _join(pair.before.key) != _join(pair.after.key):
            if _has_another_title(pair, before, after):
                pass
            elif not texts or texts.part < _SAME_TEXTS:
                doubt = Doubt.OTHER_NAME
            elif not _is_short_form(pair.before, pair.after):
                doubt = Doubt.OTHER_WORDS
            elif len(_find_same_texts(pair.before, others, before, after)) > 1:
                doubt = Doubt.SEVERAL
        elif name != pair.after.exact_key:
            doubt = Doubt.OTHER_PERIOD
        elif name and counts[0][name] != counts[1][name]:
            doubt = Doubt.REPEATED
        judged.append(Pair(pair.before, pair.after, doubt, texts))
    return judged


def _join(key: str) -> str:
    return key.replace(" ", "")


def _is_short_form(a: Column, b: Column) -> bool:
    names = [a.exact_key.split(), b.exact_key.split()]
    return (
        bool(names[0])
        and len(names[0]) == len(names[1])
        and all(
            _is_short_word(*sorted(words, key=len))
            for words in zip(*names, strict=True)
        )
    )


def _is_short_word(short: str, long: str) -> bool:
    letters = iter(long)
    return short[0] == long[0] and all(letter in letters for letter in short)


def _has_another_title(pair: Pair, before: Form, after: Form) -> bool:
    short, long = sorted(
        (tuple(map(simplify_exactly, c.names)) for c in (pair.before, pair.after)),
        key=len,
    )
    title = len(long) - len(short)
    if not short or not title or long[title:] != short:
        return False
    if not re.search(r"[^\W\d_]{3}", short[-1]):
        return False
    for form in (before, after):
        names = [simplify_exactly(c.names[-1]) for c in form.columns if c.names]
        if names.count(short[-1]) != 1:
            return False
    names = max(pair.before.names, pair.after.names, key=len)[:title]
    return not any(find_scale(name) or _PERCENT.search(name) for name in names)


def _write(column: Column) -> str:
    text = " ".join(column.names)
    if "#" in hide_periods(text):
        return ""
    return text


def _align(before: list[Column], after: list[Column]) -> list[Pair]:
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
    width = len(after) + 1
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
    if not a.names or not b.names:
        return 0.0
    if not a.group or not b.group:
        return count_shared(a.key.split(), b.key.split())
    if simplify(a.names[-1]) != simplify(b.names[-1]):
        return 0.0
    nearest = count_shared(*(simplify(column.group[-1]).split() for column in (a, b)))
    if nearest < _SAME_NAME:
        return 0.0
    return count_shared(*(simplify(" ".join(c.group)).split() for c in (a, b)))
