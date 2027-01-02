"""Tell what a run did, for an AI agent and as JSON."""

import os
from dataclasses import asdict

from driftmend.check_view import tell_details
from driftmend.compare_view import Line
from driftmend.outcome import BrokenExample, Outcome, Run


def render(run: Run) -> str:
    return "\n".join("  " * line.level + line.text for line in tell(run))


def as_data(run: Run) -> dict:
    return asdict(run)


def tell(run: Run) -> list[Line]:
    lines = [_tell_outcome(run)]
    if run.outcome is Outcome.UNDONE:
        lines.append(Line("The tables that were delivered stay as they are.", 1))
        lines.append(Line(f"The script does not read {run.file} any more.", 1))
    if run.outcome is Outcome.STOPPED:
        if run.out:
            lines.append(Line(f"{_shorten(run.out)} is as it was before.", 1))
        if last := run.last_delivery:
            text = f"Last delivered there: {last.file}, on {last.when[:10]}."
            if last.stops > 1:
                text += f" Stopped {last.stops} times since then."
            lines.append(Line(text, 1))
    if run.compared_with:
        lines.append(Line(f"Compared with {run.compared_with}.", 1))
    lines += _tell_earlier(run)
    if run.broken:
        lines += [Line(""), Line("A file of before is not read as it was", 0, "bold")]
        for example in run.broken:
            lines.append(Line(_tell_broken(example), 1))
        lines.append(
            Line("A change in the script has to add the new form and keep the old.", 1)
        )
    details = tell_details(run.check) if run.check else []
    if details and details[0].text:
        lines.append(Line(""))
    lines += details
    if run.left_out_index and run.outcome in (Outcome.FIRST, Outcome.ACCEPTED):
        some = ", ".join(map(str, run.left_out_index))
        lines += [
            Line(""),
            Line(f"The numbers of the rows are not in the table: {some}..."),
            Line("If they are data, such as years, end with .reset_index().", 1),
        ]
    lines += _tell_guesses(run)
    if what := _tell_what_to_do(run):
        lines += [Line(""), *what]
    return lines


def _tell_outcome(run: Run) -> Line:
    rows = _count(run.rows or 0, "row")
    if run.outcome is Outcome.STOPPED:
        why = "it is not sure that the table is right"
        if run.broken or (run.check and run.check.verdict == "affected"):
            why = "the script does not read well"
            why += " a file of before" if run.broken else " the new file"
        return Line(f"Stopped with {run.file}: {why}.", style="bold red")
    if run.outcome is Outcome.UNDONE:
        text = f"Repair undone: {run.changed[0]} is as it was before {run.file}."
        return Line(text, style="bold green")
    where = f" in {_shorten(run.out)}" if run.out else ""
    text = f"{rows} of {run.file}{where}"
    if run.outcome is Outcome.FIRST:
        return Line(f"First table: {text}.", style="bold green")
    if run.outcome is Outcome.WITH_DOUBTS:
        return Line(f"Delivered with doubts: {text}.", style="bold yellow")
    if run.outcome is Outcome.REPAIRED:
        return Line(f"Repaired and delivered: {text}.", style="bold green")
    if run.outcome is Outcome.ACCEPTED:
        return Line(f"Accepted: {text}.", style="bold green")
    return Line(f"Delivered: {text}.", style="bold green")


def _tell_earlier(run: Run) -> list[Line]:
    lines = []
    if run.earlier:
        text = f"{_count(run.earlier, 'file')} of before read well. Review the tables:"
        lines += [
            Line(""),
            Line(text),
            Line(f"{_shorten(run.folder)}/forms", 1),
            Line(f"First {run.first_earlier}: the others are compared with it.", 1),
        ]
    if run.left_out:
        lines += [Line(""), Line("Files of before that were not kept", style="bold")]
        lines += [Line(f"{name}: {why}", 1) for name, why in run.left_out]
    return lines


def _tell_guesses(run: Run) -> list[Line]:
    if not run.guesses:
        return []
    is_done = run.outcome is Outcome.REPAIRED
    is_one = len(run.guesses) == 1
    title = "Confirmed as the same data" if is_done else "Is it the same data?"
    lines = [Line(""), Line(title, style="bold")]
    for guess in run.guesses:
        lines += [
            Line(f'"{guess.before}" (column {guess.before_letter})', 1),
            Line(
                f"{'is' if is_done else 'seems to be'} now "
                f'"{guess.after}" (column {guess.after_letter})',
                2,
            ),
        ]
        if guess.same_name_letter and not is_done:
            text = f"The name of before is now in column {guess.same_name_letter}."
            lines.append(Line(text, 2, "yellow"))
    if not is_done:
        script = os.path.basename(run.folder)
        lines.append(
            Line(
                f"If {'it is' if is_one else 'all of them are'}, use: "
                f"drm confirm {script}",
                1,
            )
        )
    return lines


def _tell_broken(example: BrokenExample) -> str:
    if error := example.error:
        where = f"line {error.line}: " if error.line else ""
        return f"{example.file}: {where}{error.type}: {error.message}"
    return f"{example.file}: {example.difference}"


def _tell_what_to_do(run: Run) -> list[Line]:
    if run.outcome is Outcome.FIRST:
        return [
            Line("Review this table: the next ones are compared with this file."),
        ]
    if run.outcome is Outcome.WITH_DOUBTS:
        return [Line("The next files are not compared with this one.", style="dim")]
    if run.outcome is Outcome.REPAIRED:
        script, forms = run.changed
        return [
            Line("What was repaired", style="bold"),
            Line(f"{script} now reads the file with read_known, of {forms}.", 1),
            Line("It also reads the files of before. Keep both files together.", 1),
            Line(f"To go back to the script of before: drm undo {script}", 1),
        ]
    if run.outcome is not Outcome.STOPPED:
        return []
    lines = [Line("What to do", style="bold")]
    if run.repair_problem:
        lines.append(Line(f"It was not repaired. {run.repair_problem}", 1))
    elif run.can_be_repaired:
        lines.append(Line("What changed is clear. To repair the script, use --fix.", 1))
    lines.append(
        Line("If the warning is right, correct the script and use run again.", 1)
    )
    if run.has_table and not any(example.error for example in run.broken):
        lines += [
            Line("If the table is right, use accept. The table is in:", 1),
            Line(f"{_shorten(run.folder)}/pending/table.csv", 2),
        ]
    return lines


def _shorten(path: str) -> str:
    folder = os.path.join(os.getcwd(), "")
    return path.removeprefix(folder)


def _count(number: int, name: str) -> str:
    return f"{number:,} {name}{'' if number == 1 else 's'}"
