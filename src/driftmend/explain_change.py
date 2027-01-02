"""Explain to a person what changed between the files of a report."""

from collections.abc import Sequence
from dataclasses import replace
from itertools import groupby

from driftmend.compare import (
    Comparison,
    Doubt,
    File,
    FileChange,
    Pair,
    SheetChange,
)
from driftmend.compare_view import (
    find_periods,
    join_letters,
    list_columns,
    list_names,
    tell_misread,
    tell_move,
    tell_rows,
    tell_texts,
)
from driftmend.form import Column, tell_damaged
from driftmend.notes import Note, Page, Part, count, join_words

_MAX_NAMES = 4
_MAX_WHICH = 5
_MAX_TEXT = 200


def explain_comparison(comparison: Comparison) -> Page:
    answer, style = _answer(comparison)
    parts = []
    if len(comparison.groups) > 1:
        lines = [
            f"Form {number}: {_join_files(group, comparison.files)}"
            for number, group in enumerate(comparison.groups, start=1)
        ]
        parts.append(Part("Files with the same form are together", tuple(lines)))
    known: set[str] = set()
    for change in comparison.changes:
        if change.is_change:
            parts.append(_explain_file(change, known))
    parts += _explain_limits(comparison)
    lines = []
    if len(comparison.files) > 1:
        order = "date" if comparison.is_by_date else "name"
        lines.append(f"In order of {order}, each file with the one before.")
    if len(comparison.groups) > 1:
        lines.append("The form is where each column is and what it is called.")
    return Page(answer, style, tuple(lines), tuple(parts))


def _answer(comparison: Comparison) -> tuple[str, str]:
    files = count(len(comparison.files), "file")
    if not comparison.files:
        return "No file could be compared", "bold red"
    if len(comparison.files) == 1:
        return "Only one file could be read: nothing to compare", "bold yellow"
    if len(comparison.groups) > 1:
        text = f"{files} compared: {len(comparison.groups)} different forms"
        return text, "bold yellow"
    if comparison.has_changes:
        text = f"{files} compared: the same form, with small changes"
        return text, "bold yellow"
    if any(file.is_partial for file in comparison.files):
        text = f"{files} compared: the same form, in what could be compared"
        return text, "bold yellow"
    return f"{files} compared: all have the same form", "bold green"


def _join_files(group: Sequence[File], files: Sequence[File]) -> str:
    names = [file.name for file in group]
    members = {id(file) for file in group}
    places = [index for index, file in enumerate(files) if id(file) in members]
    if len(names) > _MAX_NAMES and places[-1] - places[0] == len(places) - 1:
        return f"{names[0]} to {names[-1]}, {len(names):,} files"
    return _shorten(names)


def _shorten(names: Sequence[str]) -> str:
    if more := max(0, len(names) - _MAX_NAMES):
        return f"{', '.join(names[:_MAX_NAMES])} and {more:,} more"
    return join_words(names)


def _explain_file(change: FileChange, known: set[str]) -> Part:
    lines = []
    if change.has_other_type:
        lines.append(
            f"The file is {change.after.type}, and it was {change.before.type}"
        )
    for word, forms in (("new", change.new_sheets), ("lost", change.gone_sheets)):
        if forms:
            names = _shorten([f'"{form.sheet}"' for form in forms])
            lines.append(f"{count(len(forms), f'{word} sheet')}: {names}")
    if change.has_other_order:
        names = _shorten([f'"{form.sheet}"' for form in change.after.forms])
        lines.append(f"The sheets are in another order: {names}")
    title = f"What changed in {change.after.name}, compared with {change.before.name}"

    groups: dict[Note, list[str]] = {}
    for sheet in change.sheets:
        if sheet.is_change:
            for note in _explain_sheet(sheet):
                groups.setdefault(note, []).append(sheet.after.sheet)
    notes = []
    for note, sheets in groups.items():
        where = ""
        if len(change.after.forms) > 1:
            names = _shorten([f'"{name}"' for name in sheets])
            where = f"{'sheet' if len(sheets) == 1 else 'sheets'} {names}"
            if len(sheets) == len(change.after.forms):
                where = (
                    "both sheets" if len(sheets) == 2 else f"all {len(sheets)} sheets"
                )
        why = "" if note.why in known else note.why
        known.add(note.why)
        notes.append(replace(note, where=where, why=why))
    if rows := _explain_rows(change):
        notes.append(rows)
    notes.sort(key=lambda note: note.is_minor)
    return Part(title, tuple(lines), tuple(notes), style="bold yellow")


def _explain_rows(change: FileChange) -> Note | None:
    found = []
    for sheet in change.sheets:
        if sheet.is_change and (sheet.new_rows or sheet.gone_rows):
            text = f"{len(sheet.new_rows):,} new and {len(sheet.gone_rows):,} gone"
            has_many = len(change.after.forms) > 1
            found.append(f'"{sheet.after.sheet}": {text}' if has_many else text)
    if not found:
        return None
    title = "Some names of the rows are not the same"
    return Note(title, which=_cut(found), is_minor=True)


def _cut(lines: Sequence[str]) -> tuple[str, ...]:
    shown = [
        line if len(line) <= _MAX_TEXT else f"{line[: _MAX_TEXT - 1]}…"
        for line in lines[:_MAX_WHICH]
    ]
    if more := len(lines) - len(shown):
        shown.append(f"and {more:,} more: use --ai to see all")
    return tuple(shown)


def _explain_sheet(sheet: SheetChange) -> list[Note]:
    before, after = sheet.before, sheet.after
    notes = []

    def add(title: str, which: Sequence[str] = (), **words) -> None:
        notes.append(Note(title, which=_cut(which), **words))

    def columns(items: Sequence, one: str, many: str) -> str:
        return f"{count(len(items), 'column')} {one if len(items) == 1 else many}"

    if sheet.has_other_sheet_name:
        add(
            "The sheet has another name",
            [f'"{before.sheet}" is now "{after.sheet}"'],
            why="A script that looks for the name of before does not find it.",
        )
    if sheet.is_other_report:
        add(
            "It may be another report: most columns have other names",
            [
                f"Before: {_shorten(_name(before.columns))}",
                f"Now: {_shorten(_name(after.columns))}",
            ],
            to_do="Check that it is the file that you want.",
        )
        return notes
    if sheet.has_other_unit:
        units = [f'"{f.unit}"' if f.unit else "not said" for f in (before, after)]
        add(
            "The unit is another one",
            [f"It was {units[0]}, and now it is {units[1]}"],
            why="The figures can be much bigger or smaller, without an error."
            if before.scale != after.scale
            else "",
            to_do="Check if the figures of the two files can be put together.",
        )
    if sheet.has_other_rows:
        add(
            "The table starts in another row",
            [line.text for line in tell_rows(before, after)],
            why="A script that skips a fixed number of rows reads it badly.",
        )
    if sheet.gone:
        add(
            columns(sheet.gone, "is gone", "are gone"),
            list_columns(sheet.gone),
            why="A script that uses them fails. The letters are of the file before.",
        )
    if sheet.new:
        add(columns(sheet.new, "is new", "are new"), list_columns(sheet.new))
    for column, same in sheet.candidates:
        add(
            f'"{column.name}" is gone, and new columns have its same texts',
            list_columns(same),
            to_do="Check if one of them is the same column.",
        )
    misread = [line.text for line in tell_misread(sheet.find_misread())[1:]]
    if sheet.moved:
        title = columns(sheet.moved, "is in another place", "are in another place")
        if sheet.whole_move:
            title = f"The whole table moved {tell_move(sheet.whole_move)}"
        add(
            title,
            _list_moves(sheet),
            example=misread[0] if misread else "",
            why="A script that takes a column by its letter or its place gets other "
            "data, without an error.",
        )
    elif misread:
        add(
            "Some letters have another column now",
            misread,
            why="A script that takes a column by its letter or its place gets other "
            "data, without an error.",
        )
    if sure := [pair for pair in sheet.renamed if pair.is_sure]:
        add(
            columns(sure, "has another name", "have another name")
            + " and the same data",
            list_names(sure),
            why="A script that looks for the name of before does not find it.",
        )
    if unsure := [pair for pair in sheet.renamed if not pair.is_sure]:
        add(
            columns(unsure, "has another name", "have another name")
            + ", and it may be other data",
            list_names(unsure),
            to_do="Check that the data is the same.",
        )
    if sheet.refilled:
        add(
            columns(sheet.refilled, "has", "have") + " the same name and other texts",
            [
                f'{pair.after.letter}  "{pair.after.name}"{tell_texts(pair)}'
                for pair in sheet.refilled
            ],
            to_do="Check that it is the same data.",
        )
    if repeated := sheet.find_doubtful(Doubt.REPEATED):
        add(
            "A name is in several columns, and not in as many as before",
            list_columns([pair.after for pair in repeated]),
            to_do="Check which is which.",
        )
    restyled = [pair for pair in sheet.restyled if not _has_same_words(pair)]
    if spaces := [pair.after for pair in sheet.restyled if _has_same_words(pair)]:
        add(
            columns(spaces, "has", "have") + " other spaces in the name",
            list_columns(spaces),
            why="A script that looks for the exact name does not find it.",
            is_minor=True,
        )
    if restyled:
        add(
            columns(restyled, "has its name", "have their names")
            + " written in another way",
            list_names(restyled),
            why="A script that looks for the exact name does not find it.",
            is_minor=True,
        )
    if sheet.damaged:
        add(tell_damaged(sheet.damaged).removesuffix("."), is_minor=True)
    return notes


def _has_same_words(pair: Pair) -> bool:
    return pair.before.name.split() == pair.after.name.split()


def _list_moves(sheet: SheetChange) -> list[str]:
    lines = []
    for offset, group in groupby(sheet.pairs, lambda pair: pair.offset):
        if not offset:
            continue
        run = list(group)
        first, last = run[0], run[-1]
        was = join_letters(first.before, last.before)
        now = join_letters(first.after, last.after)
        names = [" › ".join(c.group) or c.name for c in (first.after, last.after)]
        text = f'"{names[0]}"'
        if names[0] != names[1]:
            text = f'from {text} to "{names[1]}"'
        lines.append(f"{was} is now {now}: {text}")
    return lines


def _name(columns: Sequence[Column]) -> list[str]:
    return [f'{column.letter} "{column.name}"' for column in columns]


def _explain_limits(comparison: Comparison) -> list[Part]:
    parts = []
    if len(comparison.groups) > 1:
        last = comparison.files[-1]
        number = next(
            number
            for number, group in enumerate(comparison.groups, start=1)
            if any(file is last for file in group)
        )
        text = f"Form {number} is the newest: adapt the other files to it."
        parts.append(Part("To read them together", (text,)))
    if names := [change.after.name for change, _, _ in find_periods(comparison)]:
        text = "It is not a change, but a script that looks for the exact name fails."
        files = f"In {_shorten(list(dict.fromkeys(names)))}"
        title = "Some names only have another year or month"
        parts.append(Part(title, (files, text)))
    if comparison.problems:
        lines = tuple(f"{file.name}: {file.problem}" for file in comparison.problems)
        parts.append(Part("Not compared", lines, style="bold red"))
    notes: dict[tuple[str, str], list[str]] = {}
    for file in comparison.files:
        for note in file.notes:
            notes.setdefault(note, []).append(file.name)
    if notes:
        lines = tuple(
            f'Sheet "{sheet}" of {_shorten(names)}: {reason}'
            for (sheet, reason), names in notes.items()
        )
        parts.append(Part("Compared only in part", lines))
    return parts
