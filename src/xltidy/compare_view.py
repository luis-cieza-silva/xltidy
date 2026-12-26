"""Tell what changed between many files, for people, for an AI agent and as JSON.

People and agents read the same text. Nothing is cut: columns that are together and
changed in the same way are one line, with the letters of the first and the last one.
"""

from collections.abc import Callable, Iterable, Sequence
from dataclasses import dataclass
from itertools import groupby

from xltidy.compare import Comparison, File, FileChange, Pair, SheetChange
from xltidy.form import Column, Form


@dataclass(frozen=True, slots=True)
class Line:
    text: str
    # How far to the right it goes.
    level: int = 0
    # One of rich, or nothing.
    style: str = ""


# Lines of letters that have other data. All of them are in the JSON.
_MAX_MISREAD = 12


def render(comparison: Comparison) -> str:
    """Return the text for an AI agent, or for a file."""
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
    lines += _tell_limits(comparison)
    while lines and not lines[-1].text:
        lines.pop()
    return lines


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
            Line(f"Before: {_join_names(before.columns)}", 3),
            Line(f"Now: {_join_names(after.columns)}", 3),
        ]
    if sheet.has_other_unit:
        lines.append(
            Line(f"The unit is {_quote(after.unit)}; before, {_quote(before.unit)}", 2)
        )
    if sheet.has_other_rows:
        lines += _tell_rows(before, after)
    if sheet.new:
        lines.append(Line(f"New: {_count(len(sheet.new), 'column')}", 2, "green"))
        lines += [Line(text, 3) for text in _list_columns(sheet.new)]
    if sheet.gone:
        text = f"Gone: {_count(len(sheet.gone), 'column')}, in the letters of before"
        lines.append(Line(text, 2, "red"))
        lines += [Line(text, 3) for text in _list_columns(sheet.gone)]
    if sheet.whole_move:
        lines.append(
            Line(f"The whole table moved {_tell_move(sheet.whole_move)}", 2, "yellow")
        )
    elif sheet.moved:
        text = f"Moved: {_count(len(sheet.moved), 'column')}"
        lines.append(Line(text, 2, "yellow"))
    lines += [Line(text, 3) for text in _list_moves(sheet.pairs)]
    if misread := sheet.find_misread():
        lines += _tell_misread(misread)
    if sheet.renamed:
        text = f"Other name: {_count(len(sheet.renamed), 'column')}"
        lines.append(Line(f"{text}. Check that the data is the same", 2, "yellow"))
        lines += [Line(text, 3) for text in _list_names(sheet.renamed)]
    if sheet.restyled:
        count = _count(len(sheet.restyled), "column")
        text = f"Same name, written in another way: {count}"
        lines.append(Line(text, 2))
        lines += [Line(text, 3) for text in _list_names(sheet.restyled)]
    if sheet.new_rows or sheet.gone_rows:
        text = f"Names of the rows: {len(sheet.new_rows)} new, {len(sheet.gone_rows)}"
        lines.append(Line(f"{text} gone", 2, "dim"))
    return lines


def _tell_rows(before: Form, after: Form) -> list[Line]:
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


def _tell_misread(misread: list[tuple[Column, Column]]) -> list[Line]:
    """Say what each letter had and has, with a line for those that go together."""
    count = _count(len(misread), "letter")
    has = "has" if len(misread) == 1 else "have"
    lines = [Line(f"Careful if you read by letter: {count} now {has} other data", 2)]
    runs = _split(misread, lambda m: m[0].index, lambda m: _find_new_group(Pair(*m)))
    shown = 0
    for run in runs:
        groups = _find_new_group(Pair(*run[0]))
        for block in [run] if groups else [[item] for item in run]:
            if len(lines) > _MAX_MISREAD:
                break
            shown += len(block)
            letters = _join_letters(block[0][0], block[-1][0])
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


def _list_columns(columns: Sequence[Column]) -> list[str]:
    """Return a line for the columns together with the same names above."""
    lines = []
    for run in _split(columns, lambda c: c.index, lambda c: c.group):
        letters = _join_letters(run[0], run[-1])
        if len(run) == 1 or not run[0].group:
            names = ", ".join(f'"{column.name}"' for column in run)
        else:
            last = ", ".join(column.names[-1] for column in run)
            names = f'"{" › ".join(run[0].group)}": {last}'
        lines.append(f"{letters}  {names}")
    return lines


def _list_moves(pairs: Sequence[Pair]) -> list[str]:
    """Return a line for the columns that moved together."""
    lines = []
    for offset, group in groupby(pairs, lambda pair: pair.offset):
        if not offset:
            continue
        run = list(group)
        was = _join_letters(run[0].before, run[-1].before)
        now = _join_letters(run[0].after, run[-1].after)
        names = f'"{run[0].after.name}"'
        if len(run) > 1:
            names = f'from {names} to "{run[-1].after.name}"'
        lines.append(f"{was} is now {now}, {_tell_move(offset)}: {names}")
    return lines


def _list_names(pairs: Sequence[Pair]) -> list[str]:
    lines = []
    for run in _split(pairs, lambda p: p.after.index, _find_new_group):
        letters = _join_letters(run[0].after, run[-1].after)
        if groups := _find_new_group(run[0]):
            was, now = (" › ".join(group) for group in groups)
            lines.append(f'{letters}  "{was}" is now "{now}"')
            continue
        for pair in run:
            text = f'"{pair.before.name}" is now "{pair.after.name}"'
            lines.append(f"{pair.after.letter}  {text}")
    return lines


def _find_new_group(pair: Pair) -> tuple[tuple[str, ...], tuple[str, ...]] | None:
    """Return the names above that changed, before and now.

    The ones below are the same. Without any, the change is of the whole name.
    """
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
    """Put together the items of columns that touch and have the same group."""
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


def _join_letters(first: Column, last: Column) -> str:
    return (
        first.letter if first.index == last.index else f"{first.letter}:{last.letter}"
    )


def _join_names(columns: Sequence[Column]) -> str:
    return ", ".join(f'{column.letter} "{column.name}"' for column in columns)


def _tell_move(offset: int) -> str:
    side = "right" if offset > 0 else "left"
    return f"{_count(abs(offset), 'column')} to the {side}"


def _quote(text: str | None) -> str:
    return f'"{text}"' if text else "not said"


def _count(number: int, noun: str) -> str:
    return f"{number:,} {noun}{'' if number == 1 else 's'}"


def as_data(comparison: Comparison) -> dict:
    """Return everything that is known, column by column, for a program."""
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
        "written_in_another_way": [_describe_names(pair) for pair in sheet.restyled],
        "other_data_in_the_same_letter": [
            {"column": was.letter, "before": list(was.names), "now": list(now.names)}
            for was, now in sheet.find_misread()
        ],
        "new_rows": sheet.new_rows,
        "gone_rows": sheet.gone_rows,
    }


def _describe_names(pair: Pair) -> dict:
    return {
        "column": pair.after.letter,
        "before": list(pair.before.names),
        "now": list(pair.after.names),
    }


def _describe_pair[T: (File, Form)](
    before: T, after: T, take: Callable[[T], object]
) -> dict | None:
    """Return both values, or None if they are the same."""
    was, now = take(before), take(after)
    return None if was == now else {"before": was, "now": now}
