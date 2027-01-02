"""Tell if a change affects a script, for an AI agent and as JSON."""

from dataclasses import asdict

from driftmend.check import Check, Finding, Verdict
from driftmend.compare_view import Line

_MAX_HARMLESS = 8


def render(check: Check) -> str:
    return "\n".join("  " * line.level + line.text for line in tell(check))


def as_data(check: Check) -> dict:
    return asdict(check)


def tell(check: Check) -> list[Line]:
    text = f"The script ran {check.runs:,} times on copies. Nothing was changed."
    lines = [_tell_verdict(check), *tell_details(check)]
    return lines if check.problem else [*lines, Line(""), Line(text, style="dim")]


def tell_details(check: Check) -> list[Line]:
    lines = []
    if check.problem:
        return [Line(check.problem, 1)]
    if error := check.error:
        where = f"Line {error.line}: " if error.line else ""
        lines.append(Line(f"{where}{error.type}: {error.message}", 1))
    sure = [finding for finding in check.findings if finding.is_sure]
    doubts = [finding for finding in check.findings if not finding.is_sure]
    if sure:
        lines += [Line(""), Line("What affects it", style="bold")]
        for finding in sure:
            lines += _tell_finding(finding)
    elif check.error:
        text = "The reason was not found in the columns and the sheets that changed."
        lines += [Line(""), Line(text)]
    if doubts:
        lines += [Line(""), Line("Look at this", style="bold")]
        for finding in doubts:
            lines += _tell_finding(finding)
    if check.harmless:
        lines += [Line(""), Line("It changed, and does not affect it", style="bold")]
        lines += [Line(text, 1) for text in check.harmless[:_MAX_HARMLESS]]
        if more := len(check.harmless) - _MAX_HARMLESS:
            if more > 0:
                lines.append(Line(f"And {more:,} more. Use --json to see them.", 1))
    return lines


def _tell_verdict(check: Check) -> Line:
    if check.verdict is Verdict.NOT_AFFECTED:
        text = "The new file does not affect your script."
        return Line(text, style="bold green")
    if check.verdict is Verdict.AFFECTED:
        what = "it stops" if check.error else "it works, but the table has other data"
        text = f"The new file affects your script: {what}."
        return Line(text, style="bold red")
    what = "it could not be checked" if check.problem else "a person has to look at it"
    return Line(f"Not sure if the new file affects your script: {what}.", 0, "yellow")


def _tell_finding(finding: Finding) -> list[Line]:
    lines = [Line(f"{_tell_lines(finding.lines)}{finding.text}", 1)]
    if finding.is_sure:
        how = "Clear" if finding.is_clear else "Not clear"
        what = (
            "there is one way to repair it" if finding.is_clear else "it needs review"
        )
        lines.append(Line(f"{how}: {what}.", 2, "dim"))
    return lines


def _tell_lines(numbers: tuple[int, ...]) -> str:
    if not numbers:
        return ""
    *first, last = map(str, numbers)
    if not first:
        return f"Line {last}: "
    return f"Lines {', '.join(first)} and {last}: "
