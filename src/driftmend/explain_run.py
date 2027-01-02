"""Explain to a person what `check` and `run` found."""

import json
import os
import re
import shlex
from collections.abc import Sequence

from driftmend.check import Check, Finding, Guess, Kind, ScriptError, Verdict
from driftmend.notes import Page, Part, Row, count, join_words
from driftmend.outcome import BrokenExample, Outcome, Run

_RENAMED = re.compile(
    r'"([^"›]+)" is now "([^"›]+)"(?: \([\d,]+ of [\d,]+ texts are the same\))?\.?'
)
_MARKED = re.compile(r"\[(?:(space)|(\d+) spaces|(line break))\]")
_QUOTED = re.compile(r'"[^"]*"')
_FIGURES = re.compile(r'^In ("[^"]*"), ([\d,]+ figures?) (?:is|are) saved as text')
_DOUBT = " Check that it is the same data."
_MAX_HARMLESS = 8


def explain_check(check: Check, script: str, file: str) -> Page:
    parts = []
    lines = (check.problem,) if check.problem else ()
    if check.problem:
        answer, style = f"{script} could not be checked with {file}", "bold yellow"
    elif check.verdict is Verdict.NOT_AFFECTED:
        answer, style = f"{file} does not affect {script}", "bold green"
    else:
        start, style = f"{script} may give a wrong table", "bold yellow"
        if check.verdict is Verdict.AFFECTED:
            what = "fails" if check.error else "gives a wrong table"
            start, style = f"{script} {what}", "bold red"
        fix = "drm run with --fix" if check.is_clear else ""
        rows = [Row("Fix", fix)] if fix else []
        answer, parts = _explain_problems(check, start, file, "the script", script)
        lines, parts = _join_place(lines, _add_rows(parts, rows))
    parts += _explain_harmless(check)
    if not check.problem:
        ran = f"The script ran {check.runs:,} times on copies. Nothing was changed."
        parts.append(Part(lines=(ran,), style="dim"))
    return Page(answer, style, lines, tuple(parts))


def explain_run(
    run: Run, function: str = "", place: str = "", in_python: bool = False
) -> Page:
    script = place or os.path.basename(run.folder) or "the script"
    if run.outcome is Outcome.STOPPED:
        return _explain_stop(run, script, function, in_python or bool(function))
    answer, style = _answer(run)
    lines = []
    if run.outcome is Outcome.UNDONE:
        lines.append(f"It does not work with {run.file} any more.")
        lines.append("The tables that were delivered stay as they are.")
    if run.compared_with not in ("", run.file):
        lines.append(f"{run.file} was compared with {run.compared_with}.")
    parts = _explain_earlier(run)
    if run.check and run.outcome is not Outcome.DELIVERED and run.check.findings:
        problems = [
            _tell_problem(found, "", function or "the script")
            for found in _pick_problems(run.check)
        ]
        parts.append(Part("What changed", tuple(map(_start_sentence, problems))))
    if run.left_out_index and run.outcome in (Outcome.FIRST, Outcome.ACCEPTED):
        some = ", ".join(map(str, run.left_out_index))
        text = f"The names of the rows ({some}...) are not saved in the table."
        advice = "If they are data, such as years, end with .reset_index()."
        parts.append(Part("Check this", (text, advice)))
    if run.guesses:
        title = "You confirmed that it is the same data"
        parts.append(Part(title, tuple(map(_tell_guess, run.guesses))))
    if next_lines := _tell_what_is_next(run):
        parts.append(Part(lines=next_lines))
    return Page(answer, style, tuple(lines), tuple(parts))


def explain_history(records: Sequence[dict]) -> Page:
    if not records:
        return Page("There are no runs of this script", "bold")
    lines = []
    for record in records:
        when = record.get("when", "")[:16].replace("T", " ")
        parts = [record["outcome"], record.get("file", "")]
        lines.append(f"{record['number']}  {when}  {'  '.join(parts)}")
    title = f"{count(len(records), 'run')} of this script, from the first to the last"
    return Page(title, "bold", tuple(lines))


def _answer(run: Run) -> tuple[str, str]:
    if run.outcome is Outcome.UNDONE:
        return f"{run.changed[0]} is as it was before the repair", "bold green"
    is_new = run.is_new_table or not run.out
    is_second = run.outcome in (Outcome.REPAIRED, Outcome.ACCEPTED)
    name = _shorten(run.out) or ("the table" if is_second else "The table")
    done = f"{name} was {'created' if is_new else 'updated'}"
    rows = f"{count(run.rows or 0, 'row')} of {run.file}"
    match run.outcome:
        case Outcome.WITH_DOUBTS:
            return f"{done}, with doubts: {rows}", "bold yellow"
        case Outcome.REPAIRED:
            return f"Script repaired, and {done}: {rows}", "bold green"
        case Outcome.ACCEPTED:
            return f"Accepted, and {done}: {rows}", "bold green"
    return f"{done}: {rows}", "bold green"


def _explain_stop(run: Run, script: str, function: str, in_python: bool) -> Page:
    who = function or "the script"
    name = _shorten(run.out) or "The table"
    exists = run.last_delivery or (run.out and os.path.exists(run.out))
    start = f"{name} was not {'updated' if exists else 'created'}"
    parts: list[Part] = []
    can_review = run.has_table and not any(example.error for example in run.broken)
    if run.check and run.check.problem:
        text = f"{start}: {who} could not be checked with {run.file}"
        lines = (run.check.problem,)
        return Page(text, "bold yellow", lines, tuple(_explain_earlier(run)))
    if run.broken:
        answer = f"{start}: {who} does not work with an earlier file any more"
        parts.append(Part(lines=tuple(map(_tell_broken, run.broken))))
    elif run.check:
        answer, parts = _explain_problems(
            run.check, start, run.file, who, script, function, can_review
        )
    else:
        answer = f"{start}: the table of {run.file} may be wrong"
    parts = _add_rows(parts, _list_actions(run, script, function, in_python))
    notes = _tell_open_guesses(run, function)
    if run.repair_problem:
        notes.append(f"It was not repaired. {run.repair_problem}")
    if notes:
        parts.append(Part(lines=tuple(notes)))
    if can_review:
        table = f"{_shorten(run.folder)}/pending/table.csv"
        accept = f"drm accept {shlex.quote(script)}"
        if in_python:
            accept = "result = result.accept()"
        rows = (Row("Review", table), Row("Approve", accept))
        if _is_question(run.check):
            parts = _add_rows(parts, list(rows))
        else:
            parts.append(Part(lines=("If the new table is right:", *rows)))
    is_sure = run.broken or (run.check and run.check.verdict is Verdict.AFFECTED)
    style = "bold red" if is_sure else "bold yellow"
    lines, parts = _join_place((), parts)
    return Page(answer, style, lines, (*parts, *_explain_earlier(run)))


def _explain_problems(
    check: Check,
    start: str,
    file: str,
    who: str,
    script: str,
    function: str = "",
    can_review: bool = False,
) -> tuple[str, list[Part]]:
    error = _show_error(check.error, script)
    problems = _pick_problems(check, can_review)
    if not problems:
        return f"{start}: {who} fails with {file}", [Part(lines=error)]
    name = file if len(problems) == 1 else ""
    texts = [_tell_problem(problem, name, who) for problem in problems]
    details = [_show_detail(problem, script, function) for problem in problems]
    question = " Is the new table right?" if can_review and _is_question(check) else ""
    if len(problems) == 1:
        answer = f"{start}: {texts[0]}{question}"
        lines = details[0]
        where = [row for row in lines if row.label == "Where"]
        if error and not where:
            where = [row for row in error if row.label == "Where"]
        if error and not problems[0].is_sure:
            where.append(error[-1])
        lines = (*where, *(row for row in lines if row.label != "Where"))
        parts = [Part(lines=lines)] if lines else []
    else:
        answer = f"{start}: there are {len(problems)} problems with {file}.{question}"
        parts = [
            Part(f"{number}. {_start_sentence(text)}", lines)
            for number, (text, lines) in enumerate(
                zip(texts, details, strict=True), start=1
            )
        ]
        if error and not any(problem.is_sure for problem in problems):
            parts.append(Part(lines=error))
    return answer, parts


def _join_place(
    lines: tuple[str | Row, ...], parts: list[Part]
) -> tuple[tuple[str | Row, ...], list[Part]]:
    if not parts or parts[0].title:
        return lines, parts
    first, *others = parts
    place = [
        row
        for row in first.lines
        if isinstance(row, Row) and row.label in ("Where", "Error")
    ]
    rest = tuple(row for row in first.lines if row not in place)
    return (*lines, *place), [*([Part(lines=rest)] if rest else []), *others]


def _pick_problems(check: Check, can_review: bool = False) -> list[Finding]:
    findings = sorted(check.findings, key=lambda found: not found.is_sure)
    problems = [found for found in findings if found.kind is not Kind.TABLE]
    effects = [found for found in findings if found.kind is Kind.TABLE]
    if can_review and effects and _is_question(check):
        problems = []
    named = {name for found in problems for name in _QUOTED.findall(found.text)}
    for found in effects:
        names = set(_QUOTED.findall(found.text))
        if not names or not names <= named:
            problems.append(found)
            named |= names
    return problems


def _is_question(check: Check | None) -> bool:
    if not check or check.error or check.verdict is not Verdict.AFFECTED:
        return False
    sure = {found.kind for found in check.findings if found.is_sure}
    return sure <= {Kind.TABLE, Kind.TABLE_NAME, Kind.GONE}


def _tell_problem(finding: Finding, file: str, who: str) -> str:
    text = finding.text.removesuffix(_DOUBT)
    start = f"in {file}, " if file else ""
    if finding.kind is Kind.NAME and (found := _RENAMED.fullmatch(text)):
        how = "is now" if finding.is_clear else "may now be"
        return f'{start}the column "{found[1]}" {how} called "{found[2]}".'
    if found := re.fullmatch(r'(The sheet )?("[^"]*") is gone\.(.*)', text):
        what = "sheet" if found[1] else "column"
        if file:
            return f"{file} no longer has the {what} {found[2]}.{found[3]}"
        return f"the {what} {found[2]} is gone.{found[3]}"
    if finding.kind is Kind.SHEET:
        text = re.sub(
            r'^The sheet ("[^"]*") is now', r"the sheet \1 is now called", text
        )
    if finding.kind is Kind.PLACE:
        text = re.sub(r'^("[^"]*") moved from ', r"\1 moved from column ", text)
    if finding.kind is Kind.TEXT:
        text = _FIGURES.sub(r"the column \1 has \2 saved as text", text)
    if finding.kind is Kind.TABLE:
        text = text.removesuffix(", which it did not use before.")
        text = text.replace('The script now uses "', 'The script now uses the column "')
        text = re.sub(r"^The table of the script", "the new table", text)
        start = ""
    text = _name_script(text, who)
    if text[:1].isupper() and not text.startswith(who):
        text = text[0].lower() + text[1:]
    text = text if text.endswith((".", "?")) else f"{text}."
    doubt = "" if finding.is_sure else " It may not matter."
    return f"{start}{text}{doubt}"


def _name_script(text: str, who: str) -> str:
    parts = text.split('"')
    parts[::2] = [
        part.replace("The script", who).replace("the script", who)
        for part in parts[::2]
    ]
    return '"'.join(parts)


def _start_sentence(text: str) -> str:
    is_name = re.match(r"[\w.]+\(", text)
    return text if is_name else text[0].upper() + text[1:]


def _show_detail(finding: Finding, script: str, function: str) -> tuple[Row, ...]:
    rows = []
    if finding.lines:
        lines = join_words([str(line) for line in finding.lines])
        noun = "line" if len(finding.lines) == 1 else "lines"
        rows.append(Row("Where", f"{script}, {noun} {lines}"))
    if function and (code := _write_rename(finding)):
        rows.append(Row("Fix", code))
    return tuple(rows)


def _list_actions(run: Run, script: str, function: str, in_python: bool) -> list[Row]:
    if function or run.repair_problem and not run.guesses:
        return []
    if run.guesses:
        where = " (in the terminal)" if in_python else ""
        return [Row("Fix", f"drm confirm {shlex.quote(script)}{where}")]
    if not run.can_be_repaired:
        return []
    how = "add fix=True to drm.run" if in_python else "add --fix to the command"
    return [Row("Fix", how)]


def _tell_open_guesses(run: Run, function: str) -> list[str]:
    known = " ".join(
        found.text
        for found in (run.check.findings if run.check else [])
        if function and _write_rename(found)
    )
    lines = []
    for guess in run.guesses:
        if f'"{guess.before}" is now' not in known:
            lines.append(f"{_tell_guess(guess, 'may now be')}.")
        if guess.same_name_letter:
            letter = guess.same_name_letter
            lines.append(f"Careful: the old name is now in column {letter}.")
    if run.guesses or (function and _has_doubtful_fix(run.check)):
        lines.append("Use the fix only if it is the same data.")
    return lines


def _has_doubtful_fix(check: Check | None) -> bool:
    findings = check.findings if check else []
    return any(_write_rename(f) and not f.is_clear for f in findings)


def _tell_guess(guess: Guess, how: str = "is now") -> str:
    return (
        f'"{guess.before}" (column {guess.before_letter}) {how} '
        f'"{guess.after}" (column {guess.after_letter})'
    )


def _add_rows(parts: list[Part], rows: list[Row]) -> list[Part]:
    if not rows:
        return parts
    if len(parts) == 1:
        [part] = parts
        return [Part(part.title, (*part.lines, *rows))]
    return [*parts, Part(lines=tuple(rows))]


def _show_error(error: ScriptError | None, script: str) -> tuple[Row, ...]:
    if not error:
        return ()
    where = (Row("Where", f"{script}, line {error.line}"),) if error.line else ()
    return (*where, Row("Error", _tell_error(error)))


def _explain_harmless(check: Check) -> list[Part]:
    if not check.harmless:
        return []
    lines = check.harmless[:_MAX_HARMLESS]
    if (more := len(check.harmless) - _MAX_HARMLESS) > 0:
        lines.append(f"And {more:,} more. Use --json to see them.")
    return [Part("It also changed, and does not affect it", tuple(lines))]


def _write_rename(finding: Finding) -> str:
    found = _RENAMED.match(finding.text)
    if finding.kind is not Kind.NAME or not found or "look the same" in finding.text:
        return ""
    names = [
        _MARKED.sub(
            lambda mark: "\n" if mark[3] else " " * int(mark[2] or 1), found[number]
        )
        for number in (2, 1)
    ]
    if any("[special space]" in name for name in names):
        return ""
    new, old = (json.dumps(name, ensure_ascii=False) for name in names)
    return f"df = df.rename(columns={{{new}: {old}}})"


def _explain_earlier(run: Run) -> list[Part]:
    parts = []
    if run.earlier:
        lines = (
            f"Review their tables in {_shorten(run.folder)}/forms",
            f"Start with {run.first_earlier}: the others are compared with it.",
        )
        title = f"The script made the table of {count(run.earlier, 'earlier file')}"
        parts.append(Part(title, lines))
    if run.left_out:
        lines = tuple(f"{name}: {why}" for name, why in run.left_out)
        parts.append(Part("Earlier files that were not kept", lines))
    return parts


def _tell_what_is_next(run: Run) -> tuple[str | Row, ...]:
    if run.outcome is Outcome.FIRST:
        table = "this table" if run.out else "result.table"
        return (f"Review {table}: the next files are compared with this one.",)
    if run.outcome is Outcome.WITH_DOUBTS:
        return ("The next files are not compared with this one.",)
    if run.outcome is Outcome.REPAIRED:
        changed, forms = run.changed
        return (
            f"{changed} now works with this file and also with the earlier ones.",
            f"Keep {forms} next to it: it has the names of each file.",
            Row("Undo", f"drm undo {shlex.quote(changed)}"),
        )
    return ()


def _tell_broken(example: BrokenExample) -> str:
    if error := example.error:
        where = f"line {error.line}: " if error.line else ""
        return f"{example.file}: {where}{_tell_error(error)}"
    return f"{example.file}: {example.difference}"


def _tell_error(error: ScriptError) -> str:
    return f"{error.type}: {error.message}"


def _shorten(path: str) -> str:
    return path.removeprefix(os.path.join(os.getcwd(), ""))
