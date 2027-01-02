"""Tell what changed between many files, for an AI agent and as JSON."""

from collections.abc import Callable, Iterable, Sequence
from dataclasses import dataclass
from itertools import groupby

from driftmend.compare import (
    Comparison,
    Doubt,
    File,
    FileChange,
    Pair,
    Shared,
    SheetChange,
)
from driftmend.form import (
    Column,
    Form,
    name_cell,
    repair_letters,
    tell_damaged,
    tell_names,
)


@dataclass(frozen=True, slots=True)
class Line:
    text: str
    level: int = 0
    style: str = ""


_MAX_MISREAD = 12


def render(comparison: Comparison) -> str:
    return "\n".join("  " * line.level + line.text for line in tell(comparison))


def tell(comparison: Comparison) -> list[Line]:
    lines = [*_tell_summary(comparison), Line("")]
    unchanged = []
    for change in comparison.changes:
        if change.is_change:
            lines += [*_tell_file(change), Line("")]
        else:
            unchanged.append(change.after.name)
    if unchanged and comparison.has_changes:
        lines += [
            Line("Same form as the file before", style="bold"),
            Line(", ".join(unchanged), 1),
            Line(""),
        ]
    if len(comparison.groups) > 1:
        lines += [*_tell_how_to_join(comparison), Line("")]
    if names := [change.after.name for change, _, _ in find_periods(comparison)]:
        lines += [
            Line(
                "Only the period changes in some names, which is not a change",
                style="dim",
            ),
            Line(
                f"{', '.join(dict.fromkeys(names))}. A script that looks for the exact "
                "name does not find it.",
                1,
            ),
            Line(""),
        ]
    lines += _tell_limits(comparison)
    while lines and not lines[-1].text:
        lines.pop()
    return lines


def find_periods(
    comparison: Comparison,
) -> list[tuple[FileChange, SheetChange, list[Pair]]]:
    return [
        (change, sheet, pairs)
        for change in comparison.changes
        for sheet in change.sheets
        if (pairs := sheet.find_doubtful(Doubt.OTHER_PERIOD))
    ]


def _tell_summary(comparison: Comparison) -> list[Line]:
    count = _count(len(comparison.files), "file")
    forms = len(comparison.groups)
    if not comparison.files:
        return [Line("No file could be compared.", style="bold red")]
    if len(comparison.files) == 1:
        return [Line("Only one file could be read: nothing to compare.", style="bold")]
    if forms > 1:
        lines = [
            Line(f"{count} compared: {forms} different forms", style="bold yellow")
        ]
    elif comparison.has_changes:
        text = f"{count} compared: the same form, with small changes"
        lines = [Line(text, style="bold yellow")]
    elif any(file.is_partial for file in comparison.files):
        text = f"{count} compared: the same form, in what could be compared"
        lines = [Line(text, style="bold yellow")]
    else:
        lines = [Line(f"{count} compared: all have the same form", style="bold green")]
    order = "their dates" if comparison.is_by_date else "their names"
    lines.append(Line(f"In the order of {order}, each one with the file before.", 0))
    if forms > 1:
        lines.append(Line(""))
        for number, group in enumerate(comparison.groups, start=1):
            names = ", ".join(file.name for file in group)
            lines.append(Line(f"Form {number}: {names}", 1))
    return lines


def _tell_file(change: FileChange) -> list[Line]:
    title = f"What changed in {change.after.name} (before: {change.before.name})"
    lines = [Line(title, style="bold yellow" if change.moves_columns else "bold")]
    if change.has_other_type:
        lines.append(
            Line(f"The file is {change.after.type}; before, {change.before.type}", 1)
        )
    for form in change.new_sheets:
        lines.append(Line(f'New sheet: "{form.sheet}"', 1))
    for form in change.gone_sheets:
        lines.append(Line(f'This sheet is gone: "{form.sheet}"', 1))
    if change.has_other_order:
        names = ", ".join(f'"{form.sheet}"' for form in change.after.forms)
        lines.append(Line(f"The sheets are in another order: {names}", 1))
    for sheet in change.sheets:
        if sheet.is_change:
            lines.append(Line(f'Sheet "{sheet.after.sheet}"', 1, "bold"))
            lines += _tell_sheet(sheet)
    return lines


def _tell_sheet(sheet: SheetChange) -> list[Line]:
    before, after = sheet.before, sheet.after
    lines = []
    if sheet.has_other_sheet_name:
        lines.append(Line(f'The sheet was called "{before.sheet}"', 2))
    if sheet.is_other_report:
        return [
            *lines,
            Line("Most columns have other names. It may be another report.", 2),
            Line(f"Before: {join_names(before.columns)}", 3),
            Line(f"Now: {join_names(after.columns)}", 3),
        ]
    if sheet.has_other_unit:
        lines.append(
            Line(f"The unit is {_quote(after.unit)}; before, {_quote(before.unit)}", 2)
        )
    if sheet.has_other_rows:
        lines += tell_rows(before, after)
    if sheet.new:
        lines.append(Line(f"New: {_count(len(sheet.new), 'column')}", 2, "green"))
        lines += [Line(text, 3) for text in list_columns(sheet.new)]
    if sheet.gone:
        text = f"Gone: {_count(len(sheet.gone), 'column')}, in the letters of before"
        lines.append(Line(text, 2, "red"))
        lines += [Line(text, 3) for text in list_columns(sheet.gone)]
    for column, same in sheet.candidates:
        text = f'{column.letter} "{column.name}" is gone, and these new columns have'
        lines.append(Line(f"{text} the same texts. Check if one is it", 2, "yellow"))
        lines += [Line(text, 3) for text in list_columns(same)]
    if sheet.whole_move:
        lines.append(
            Line(f"The whole table moved {tell_move(sheet.whole_move)}", 2, "yellow")
        )
    elif sheet.moved:
        text = f"Moved: {_count(len(sheet.moved), 'column')}"
        lines.append(Line(text, 2, "yellow"))
    lines += [Line(text, 3) for text in list_moves(sheet.pairs)]
    if misread := sheet.find_misread():
        lines += tell_misread(misread)
    if sure := [pair for pair in sheet.renamed if pair.is_sure]:
        text = f"Other name, and the same data: {_count(len(sure), 'column')}"
        lines.append(Line(text, 2, "yellow"))
        lines += [Line(text, 3) for text in list_names(sure)]
    if unsure := [pair for pair in sheet.renamed if not pair.is_sure]:
        text = f"Other name: {_count(len(unsure), 'column')}"
        lines.append(Line(f"{text}. Check that the data is the same", 2, "yellow"))
        lines += [Line(text, 3) for text in list_names(unsure)]
    if sheet.refilled:
        text = f"Same name, and other texts: {_count(len(sheet.refilled), 'column')}"
        lines.append(Line(f"{text}. Check that it is the same data", 2, "yellow"))
        lines += [
            Line(f'{pair.after.letter}  "{pair.after.name}"{tell_texts(pair)}', 3)
            for pair in sheet.refilled
        ]
    if repeated := sheet.find_doubtful(Doubt.REPEATED):
        text = f"Same name as others: {_count(len(repeated), 'column')}"
        lines.append(
            Line(f"{text}, and not as many as before. Check which is which", 2)
        )
        lines += [
            Line(text, 3) for text in list_columns([pair.after for pair in repeated])
        ]
    if sheet.restyled:
        count = _count(len(sheet.restyled), "column")
        text = f"Same name, written in another way: {count}"
        lines.append(Line(text, 2))
        lines += [Line(text, 3) for text in list_names(sheet.restyled)]
    if sheet.damaged:
        lines.append(Line(tell_damaged(sheet.damaged), 2, "yellow"))
    if sheet.new_rows or sheet.gone_rows:
        text = f"Names of the rows: {len(sheet.new_rows)} new, {len(sheet.gone_rows)}"
        lines.append(Line(f"{text} gone", 2, "dim"))
    return lines


def tell_rows(before: Form, after: Form) -> list[Line]:
    lines = []
    starts = [form.header and form.header[0] for form in (before, after)]
    if starts[0] != starts[1]:
        was, now = (f"row {row}" if row else "no row" for row in starts)
        lines.append(Line(f"The header starts in {now}; before, in {was}", 2))
    if before.first_data_row != after.first_data_row:
        was, now = (
            f"row {row}" if row else "no row"
            for row in (before.first_data_row, after.first_data_row)
        )
        lines.append(Line(f"The data starts in {now}; before, in {was}", 2))
    return lines


def tell_misread(misread: list[tuple[Column, Column]]) -> list[Line]:
    count = _count(len(misread), "letter")
    has = "has" if len(misread) == 1 else "have"
    lines = [Line(f"Careful if you read by letter: {count} now {has} other data", 2)]
    runs = _split(misread, lambda m: m[0].index, lambda m: find_new_group(Pair(*m)))
    shown = 0
    for run in runs:
        groups = find_new_group(Pair(*run[0]))
        for block in [run] if groups else [[item] for item in run]:
            if len(lines) > _MAX_MISREAD:
                break
            shown += len(block)
            letters = join_letters(block[0][0], block[-1][0])
            was, now = block[0][0].name, block[0][1].name
            if len(block) > 1 and groups:
                was, now = (" › ".join(group) for group in groups)
            lines.append(Line(f'{letters} was "{was}", and now it is "{now}"', 3))
    if left := len(misread) - shown:
        lines.append(
            Line(f"And {_count(left, 'letter')} more: see them with --json", 3)
        )
    return lines


def _tell_how_to_join(comparison: Comparison) -> list[Line]:
    last = comparison.files[-1]
    number, newest = next(
        (number, group)
        for number, group in enumerate(comparison.groups, start=1)
        if last in group
    )
    others = len(comparison.files) - len(newest)
    others = f"{others} files" if others > 1 else "file"
    return [
        Line("To read them together", style="bold"),
        Line(f"Form {number} is the newest: adapt the other {others} to it.", 1),
    ]


def _tell_limits(comparison: Comparison) -> list[Line]:
    lines = []
    if comparison.problems:
        lines.append(Line("Not compared", style="bold red"))
        lines += [
            Line(f"{file.name}: {file.problem}", 1) for file in comparison.problems
        ]
        lines.append(Line(""))
    notes: dict[tuple[str, str], list[str]] = {}
    for file in comparison.files:
        for note in file.notes:
            notes.setdefault(note, []).append(file.name)
    if notes:
        lines.append(Line("Compared only in part", style="bold"))
        for (sheet, reason), names in notes.items():
            lines.append(Line(f'Sheet "{sheet}" of {", ".join(names)}: {reason}', 1))
    return lines


def list_columns(columns: Sequence[Column]) -> list[str]:
    lines = []
    for run in _split(columns, lambda c: c.index, lambda c: c.group):
        letters = join_letters(run[0], run[-1])
        if len(run) == 1 or not run[0].group:
            names = ", ".join(f'"{column.name}"' for column in run)
        else:
            last = ", ".join(column.names[-1] for column in run)
            names = f'"{" › ".join(run[0].group)}": {last}'
        lines.append(f"{letters}  {names}")
    return lines


def list_moves(pairs: Sequence[Pair]) -> list[str]:
    lines = []
    for offset, group in groupby(pairs, lambda pair: pair.offset):
        if not offset:
            continue
        run = list(group)
        was = join_letters(run[0].before, run[-1].before)
        now = join_letters(run[0].after, run[-1].after)
        names = f'"{run[0].after.name}"'
        if len(run) > 1:
            names = f'from {names} to "{run[-1].after.name}"'
        lines.append(f"{was} is now {now}, {tell_move(offset)}: {names}")
    return lines


def list_names(pairs: Sequence[Pair]) -> list[str]:
    lines = []
    for run in _split(
        pairs, lambda p: p.after.index, lambda p: (find_new_group(p), tell_texts(p))
    ):
        letters = join_letters(run[0].after, run[-1].after)
        if groups := find_new_group(run[0]):
            was, now = (" › ".join(group) for group in groups)
            lines.append(f'{letters}  "{was}" is now "{now}"{tell_texts(run[0])}')
            continue
        for pair in run:
            text = tell_names(pair.before, pair.after)
            lines.append(f"{pair.after.letter}  {text}{tell_texts(pair)}")
    return lines


def tell_texts(pair: Pair) -> str:
    if not pair.texts or pair.before.key == pair.after.key and pair.is_sure:
        return ""
    text = f"{pair.texts.count:,} of {pair.texts.total:,} texts are the same"
    if pair.doubt is Doubt.OTHER_WORDS:
        text += ", but the name has other words"
    elif pair.doubt is Doubt.SEVERAL:
        text += ", but other new columns have them too"
    return f" ({text})"


def find_new_group(pair: Pair) -> tuple[tuple[str, ...], tuple[str, ...]] | None:
    was, now = pair.before.names, pair.after.names
    shared = 0
    while shared < min(len(was), len(now)) - 1 and was[-1 - shared] == now[-1 - shared]:
        shared += 1
    if not shared:
        return None
    return was[:-shared], now[:-shared]


def _split[T](
    items: Iterable[T], index: Callable[[T], int], group: Callable[[T], object]
) -> list[list[T]]:
    runs: list[list[T]] = []
    for item in items:
        last = runs[-1][-1] if runs else None
        if (
            last is not None
            and index(item) == index(last) + 1
            and group(item) == group(last)
        ):
            runs[-1].append(item)
        else:
            runs.append([item])
    return runs


def join_letters(first: Column, last: Column) -> str:
    return (
        first.letter if first.index == last.index else f"{first.letter}:{last.letter}"
    )


def join_names(columns: Sequence[Column]) -> str:
    return ", ".join(f'{column.letter} "{column.name}"' for column in columns)


def tell_move(offset: int) -> str:
    side = "right" if offset > 0 else "left"
    return f"{_count(abs(offset), 'column')} to the {side}"


def _quote(text: str | None) -> str:
    return f'"{text}"' if text else "not said"


def _count(number: int, noun: str) -> str:
    return f"{number:,} {noun}{'' if number == 1 else 's'}"


def as_data(comparison: Comparison) -> dict:
    numbers = {
        id(file): number
        for number, group in enumerate(comparison.groups, start=1)
        for file in group
    }
    return {
        "has_changes": comparison.has_changes,
        "order": "date" if comparison.is_by_date else "name",
        "files": [
            {
                "file": file.name,
                "form": numbers[id(file)],
                "sheets": [_describe_form(form) for form in file.forms],
                "compared_in_part": [
                    {"sheet": sheet, "reason": reason} for sheet, reason in file.notes
                ],
            }
            for file in comparison.files
        ],
        "not_compared": [
            {"file": file.name, "reason": file.problem} for file in comparison.problems
        ],
        "changes": [
            _describe_change(change)
            for change in comparison.changes
            if change.is_change
        ],
        "names_with_another_period": [
            {
                "file": change.after.name,
                "before": change.before.name,
                "sheet": sheet.after.sheet,
                "columns": [_describe_names(pair) for pair in pairs],
            }
            for change, sheet, pairs in find_periods(comparison)
        ],
    }


def _describe_form(form: Form) -> dict:
    return {
        "sheet": form.sheet,
        "header_rows": list(form.header) if form.header else None,
        "first_data_row": form.first_data_row,
        "unit": form.unit,
        "columns": [_describe_column(column) for column in form.columns],
    }


def _describe_column(column: Column) -> dict:
    return {"column": column.letter, "name": list(column.names)}


def _describe_change(change: FileChange) -> dict:
    return {
        "file": change.after.name,
        "before": change.before.name,
        "moves_columns": change.moves_columns,
        "file_type": _describe_pair(change.before, change.after, lambda f: f.type),
        "new_sheets": [form.sheet for form in change.new_sheets],
        "gone_sheets": [form.sheet for form in change.gone_sheets],
        "sheets": [_describe_sheet(s) for s in change.sheets if s.is_change],
    }


def _describe_sheet(sheet: SheetChange) -> dict:
    before, after = sheet.before, sheet.after
    return {
        "sheet": after.sheet,
        "sheet_name": _describe_pair(before, after, lambda f: f.sheet),
        "unit": (
            {"before": before.unit, "now": after.unit} if sheet.has_other_unit else None
        ),
        "header_row": _describe_pair(before, after, lambda f: f.header and f.header[0]),
        "first_data_row": _describe_pair(before, after, lambda f: f.first_data_row),
        "may_be_another_report": sheet.is_other_report,
        "table_moved": sheet.whole_move,
        "new": [_describe_column(column) for column in sheet.new],
        "gone": [_describe_column(column) for column in sheet.gone],
        "moved": [
            {
                "name": list(pair.after.names),
                "before": pair.before.letter,
                "now": pair.after.letter,
            }
            for pair in sheet.moved
        ],
        "renamed": [_describe_names(pair) for pair in sheet.renamed],
        "same_name_and_other_texts": [_describe_names(p) for p in sheet.refilled],
        "not_sure": [
            {**_describe_names(pair), "reason": str(pair.doubt)}
            for pair in sheet.pairs
            if not pair.is_sure
        ],
        "gone_with_the_same_texts_in": [
            {
                "gone": _describe_column(column),
                "new": [_describe_column(c) for c in same],
            }
            for column, same in sheet.candidates
        ],
        "written_in_another_way": [_describe_names(pair) for pair in sheet.restyled],
        "other_data_in_the_same_letter": [
            {"column": was.letter, "before": list(was.names), "now": list(now.names)}
            for was, now in sheet.find_misread()
        ],
        "damaged_letters": [
            {"cell": name_cell(place), "text": text, "may_be": repair_letters(text)}
            for place, text in sheet.damaged.items()
        ],
        "new_rows": sheet.new_rows,
        "gone_rows": sheet.gone_rows,
    }


def _describe_names(pair: Pair) -> dict:
    return {
        "column": pair.after.letter,
        "before": list(pair.before.names),
        "now": list(pair.after.names),
        "same_texts": _describe_texts(pair.texts),
    }


def _describe_texts(texts: Shared | None) -> dict | None:
    return {"count": texts.count, "of": texts.total} if texts else None


def _describe_pair[T: (File, Form)](
    before: T, after: T, take: Callable[[T], object]
) -> dict | None:
    was, now = take(before), take(after)
    return None if was == now else {"before": was, "now": now}
