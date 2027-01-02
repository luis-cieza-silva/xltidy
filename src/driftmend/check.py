"""Say if a change of a file affects the script that reads it, and in which lines."""

import json
import shutil
import sys
import tempfile
from collections import Counter
from collections.abc import Sequence
from dataclasses import dataclass, field, replace
from difflib import SequenceMatcher
from enum import StrEnum
from pathlib import Path

from driftmend._dates import hide_years, shorten_school_years
from driftmend._figures import COMMA, PERIOD, read_figure
from driftmend._local import run_locally
from driftmend._process import RunError, clean
from driftmend.compare import Doubt, File, FileChange, Pair, SheetChange, compare_pair
from driftmend.form import Column, simplify, tell_damaged, tell_names
from driftmend.usage import Usage, read_usage

TIMEOUT = 300
_ALIKE_NAME = 0.5
_PROGRAM = "import driftmend._script as script\nscript.main()"
_WHOLE = ["*"]
IN_TABLE = ", and the table gets the new name"
_MAX_CELLS = 5
_SIDES = "start", "end"
_MARKS = {COMMA: "comma", PERIOD: "period"}


class Verdict(StrEnum):
    NOT_AFFECTED = "not affected"
    AFFECTED = "affected"
    NOT_SURE = "not sure"


class Kind(StrEnum):
    SHEET = "sheet"
    NAME = "name"
    GONE = "gone"
    PLACE = "place"
    CONTENT = "content"
    PERIOD = "period"
    UNIT = "unit"
    LETTERS = "letters"
    TEXT = "text"
    ROWS = "rows"
    TABLE = "table"
    TABLE_NAME = "table name"
    LIMIT = "limit"


@dataclass(frozen=True, slots=True)
class Finding:
    kind: Kind
    text: str
    lines: tuple[int, ...] = ()
    # False: a person has to look at it.
    is_sure: bool = True
    # Only one way to repair it.
    is_clear: bool = False


@dataclass(frozen=True, slots=True)
class ScriptError:
    type: str
    message: str
    line: int | None = None


@dataclass(slots=True)
class Check:
    verdict: Verdict
    findings: list[Finding] = field(default_factory=list)
    error: ScriptError | None = None
    problem: str | None = None
    harmless: list[str] = field(default_factory=list)
    runs: int = 0

    @property
    def is_clear(self) -> bool:
        return (
            self.verdict is Verdict.AFFECTED
            and bool(self.findings)
            and all(finding.is_clear for finding in self.findings)
        )


@dataclass(frozen=True, slots=True)
class Guess:
    sheet: str
    before: str
    before_letter: str
    after: str
    after_letter: str
    # Where the old name is now, if over another column.
    same_name_letter: str = ""


@dataclass(frozen=True, slots=True)
class Made:
    table: bytes | None = None
    error: ScriptError | None = None
    # First values of an unnamed index.
    left_out: tuple[int, ...] = ()


@dataclass(slots=True)
class Review:
    check: Check
    after: Made = field(default_factory=Made)
    examples: list[Made] = field(default_factory=list)
    change: FileChange | None = None
    used: dict = field(default_factory=dict)
    guesses: list[Guess] = field(default_factory=list)


def check_script(
    script: Path, before: Path, after: Path, *, timeout: float = TIMEOUT
) -> Check:
    return review_script(script, before, after, timeout=timeout).check


def review_script(
    script: Path,
    before: Path,
    after: Path,
    examples: Sequence[Path] = (),
    *,
    confirmed: Sequence[Guess] = (),
    folder: Path | None = None,
    timeout: float = TIMEOUT,
) -> Review:
    try:
        usage = read_usage(script.read_bytes())
    except (SyntaxError, ValueError) as error:
        return Review(_stop(f"The script is not valid Python: {error}"))
    change = settle(compare_pair(before, after), confirmed)
    for file in (change.before, change.after):
        if file.problem:
            problem = f"{file.name} could not be compared. {file.problem}"
            return Review(_stop(problem))
    try:
        answer, tables = _run(script, before, after, examples, change, folder, timeout)
    except RunError as error:
        return Review(_stop(str(error)))
    made = [_read_made(name, answer, tables) for name in _name_tables(examples)]
    used = answer.get("before", {}).get("sheets", {})
    check = judge(change, usage, answer)
    guesses = []
    if check.verdict is Verdict.AFFECTED and not check.is_clear:
        guesses = _find_guesses(change, used)
        if not judge(settle(change, guesses), usage, answer).is_clear:
            guesses = []
    return Review(check, made[0], made[1:], change, used, guesses)


def _find_guesses(change: FileChange, used: dict) -> list[Guess]:
    return [
        _make_guess(sheet, pair)
        for sheet in change.sheets
        for pair in [*sheet.pairs, *_pair_candidates(sheet)]
        if not pair.is_sure
        and str(pair.before.index)
        in (used.get(sheet.before.sheet) or {}).get("columns", {})
    ]


def _pair_candidates(sheet: SheetChange) -> list[Pair]:
    times = Counter(c.index for _, same in sheet.candidates for c in same)
    return [
        Pair(column, same[0], Doubt.OTHER_WORDS)
        for column, same in sheet.candidates
        if len(same) == 1 and times[same[0].index] == 1 and same[0] in sheet.new
    ]


def _make_guess(sheet: SheetChange, pair: Pair) -> Guess:
    before, after = pair.before, pair.after
    same = [c for c in sheet.after.columns if c.exact_key == before.exact_key]
    return Guess(
        sheet.before.sheet,
        before.name,
        before.letter,
        after.name,
        after.letter,
        same[0].letter if len(same) == 1 and same[0] is not after else "",
    )


def settle(change: FileChange, confirmed: Sequence[Guess]) -> FileChange:
    if not confirmed:
        return change
    sheets = [_settle_sheet(sheet, confirmed) for sheet in change.sheets]
    return replace(change, sheets=sheets)


def _settle_sheet(sheet: SheetChange, confirmed: Sequence[Guess]) -> SheetChange:
    pairs = [
        replace(pair, doubt=None) if _make_guess(sheet, pair) in confirmed else pair
        for pair in sheet.pairs
    ]
    found = [
        replace(pair, doubt=None)
        for pair in _pair_candidates(sheet)
        if _make_guess(sheet, pair) in confirmed
    ]
    before = {pair.before.index for pair in found}
    after = {pair.after.index for pair in found}
    return replace(
        sheet,
        pairs=sorted([*pairs, *found], key=lambda pair: pair.after.index),
        renamed=[*sheet.renamed, *found],
        gone=[c for c in sheet.gone if c.index not in before],
        new=[c for c in sheet.new if c.index not in after],
        candidates=[(c, s) for c, s in sheet.candidates if c.index not in before],
    )


def _name_tables(examples: Sequence[Path]) -> list[str]:
    return ["after", *map(str, range(len(examples)))]


def _read_made(name: str, answer: dict, tables: dict[str, bytes]) -> Made:
    result = answer["tables"].get(name, {"error": answer.get("problem")})
    error = result["error"]
    if name in tables and not error:
        return Made(tables[name], left_out=tuple(result["left_out"]))
    return Made(error=_read_error(error) if error else None)


def _stop(problem: str, runs: int = 0) -> Check:
    return Check(Verdict.NOT_SURE, problem=problem, runs=runs)


def _run(
    script: Path,
    before: Path,
    after: Path,
    examples: Sequence[Path],
    change: FileChange,
    script_folder: Path | None,
    timeout: float,
) -> tuple[dict, dict[str, bytes]]:
    with tempfile.TemporaryDirectory() as folder:
        copies = {}
        files = [before, after, *examples]
        names = ["before", *_name_tables(examples)]
        for name, path in zip(names, files, strict=True):
            copies[name] = Path(folder, name, "file", path.name)
            copies[name].parent.mkdir(parents=True)
            shutil.copyfile(path, copies[name])
        tables = {name: Path(folder, name, "table.csv") for name in names[1:]}
        request = {
            "script": str(script.resolve()),
            "folder": str(script_folder.resolve()) if script_folder else "",
            "before": [str(copies["before"]), list_first_rows(change.before)],
            "after": [str(copies["after"]), list_first_rows(change.after)],
            "tables": {n: [str(copies[n]), str(path)] for n, path in tables.items()},
        }
        output, errors = run_locally(
            _PROGRAM, json.dumps(request).encode(), timeout, str(Path.cwd())
        )
        made = {n: path.read_bytes() for n, path in tables.items() if path.exists()}
    try:
        return json.loads(output), made
    except ValueError as error:
        last = errors.splitlines()[-1] if errors else "It said nothing."
        raise RunError(f"The script ended all the program. {last}") from error


def list_first_rows(file: File) -> dict[str, int]:
    return {f.sheet: f.first_data_row for f in file.forms if f.first_data_row}


def judge(change: FileChange, usage: Usage, answer: dict) -> Check:
    if "problem" in answer:
        error = _read_error(answer["problem"])
        if error.type == "ModuleNotFoundError":
            return _stop(
                f"{error.message}. The script runs with the Python of this tool, so "
                f"install there what it needs: {sys.executable}"
            )
        where = f" in line {error.line}" if error.line else ""
        return _stop(
            "The script does not work with the file of before, so there is nothing to "
            f"compare. {error.type}{where}: {error.message}"
        )
    before, after = answer["before"], answer.get("after")
    runs = answer["runs"]
    tables = [table for table in (before, after) if table]
    if not all(table["is_repeatable"] for table in tables):
        return _stop(
            "The script gives another table each time with the same file, so they "
            "cannot be compared.",
            runs,
        )
    if not all(table["is_plain"] for table in tables):
        return _stop(
            "The script gives another table when it is watched, so it is not known "
            "what it uses.",
            runs,
        )
    if not before["sheets"]:
        return _stop(
            "The script did not read the file with pandas, so it is not known what it "
            "uses.",
            runs,
        )
    if not any(sheet and sheet["columns"] for sheet in before["sheets"].values()):
        return _stop(
            "The table of the script is the same with other data in the file, so it is "
            "not known what it uses.",
            runs,
        )
    error = _read_error(answer["error"]) if "error" in answer else None
    judged = _Judge(change, usage, before, after, answer.get("misread", {}))
    judged.review()
    findings = sorted(
        dict.fromkeys(judged.findings), key=lambda f: (not f.is_sure, f.lines or (0,))
    )
    if error or any(finding.is_sure for finding in findings):
        verdict = Verdict.AFFECTED
    else:
        verdict = Verdict.NOT_SURE if findings else Verdict.NOT_AFFECTED
    return Check(verdict, findings, error, harmless=judged.harmless, runs=runs)


def _read_error(data: dict) -> ScriptError:
    message = " ".join(clean(data["message"]).split())
    return ScriptError(clean(data["type"]), message, data["line"])


class _Judge:
    def __init__(
        self,
        change: FileChange,
        usage: Usage,
        before: dict,
        after: dict | None,
        misread: dict,
    ):
        self._change = change
        self._usage = usage
        self._before = before
        self._after = after
        self._misread = misread
        self.findings: list[Finding] = []
        self.harmless: list[str] = []
        self.table_names = self._find_table_names()
        self.told_names: set[str] = set()

    def _find_table_names(self) -> dict[str, str]:
        if not self._after:
            return {}
        some, others = (
            {simplify(name) for name in table["columns"]}
            for table in (self._before, self._after)
        )
        found = [
            names
            for sheet in self._change.sheets
            for pair in sheet.pairs
            if str(pair.before.index) in _get_used(self._before, sheet)
            and (names := _name_in_table(pair))
            and names[0] in some - others
            and names[1] in others - some
        ]
        times = [Counter(names[n] for names in found) for n in (0, 1)]
        return {a: b for a, b in found if times[0][a] == times[1][b] == 1}

    def _add(self, kind: Kind, text: str, lines=(), **options) -> None:
        self.findings.append(Finding(kind, text, tuple(lines), **options))

    def review(self) -> None:
        for name, used in self._before["sheets"].items():
            if used is None:
                text = f'The data of the sheet "{name}" could not be found.'
                self._add(Kind.LIMIT, text, is_sure=False)
            elif used["columns"]:
                self._review_sheet(name, used)
        if self._after:
            self._review_table()

    def _review_sheet(self, name: str, used: dict) -> None:
        lines = self._usage.find_sheet(name)
        sheet = next((s for s in self._change.sheets if s.before.sheet == name), None)
        if sheet is None:
            self._add(Kind.SHEET, f'The sheet "{name}" is gone.', lines)
            return
        now = sheet.after.sheet
        read = self._after["sheets"].get(now) if self._after else None
        if self._after and now not in self._after["sheets"]:
            others = ", ".join(f'"{other}"' for other in self._after["sheets"])
            text = f'The sheet "{name}" is now "{now}", and the script reads {others}.'
            self._add(Kind.SHEET, text, lines, is_clear=self._is_only_sheet(sheet))
        elif name != now:
            text = f'The sheet "{name}" is now "{now}".'
            if self._after:
                self.harmless.append(text)
            elif lines:
                is_clear = self._is_only_sheet(sheet)
                self._add(Kind.SHEET, text, lines, is_clear=is_clear)
        if reason := _find_limit(sheet):
            self._add(Kind.LIMIT, f'Sheet "{now}": {reason}', is_sure=False)
            return
        if sheet.before.scale != sheet.after.scale:
            units = [f.unit or "not said" for f in (sheet.before, sheet.after)]
            text = f'The unit was "{units[0]}", and now it is "{units[1]}".'
            self._add(Kind.UNIT, text)
        self._review_letters(sheet, used, read)
        misread = read["misread"] if read else self._misread.get(now, {})
        self._review_figures(sheet, used, misread)
        _Columns(self, sheet, used, read).review()

    def _review_letters(
        self, sheet: SheetChange, used: dict, read: dict | None
    ) -> None:
        columns = {
            pair.after.index
            for pair in sheet.pairs
            if str(pair.before.index) in used["columns"]
        }
        if read:
            columns |= {int(index) for index in read["columns"]}
        damaged = {
            place: text
            for place, text in sheet.damaged.items()
            if read is None or place[1] in columns
        }
        if damaged:
            self._add(Kind.LETTERS, tell_damaged(damaged), is_sure=False)
        elif sheet.damaged:
            text = tell_damaged(sheet.damaged)
            self.harmless.append(f"{text} The script does not use that column.")

    def _review_figures(self, sheet: SheetChange, used: dict, now: dict) -> None:
        pairs = {pair.after.index: pair.before for pair in sheet.pairs}
        for index, found in now.items():
            column = pairs.get(int(index))
            old = used["marks"].get(str(column.index)) if column else None
            mark, taken = found["mark"], found["taken"]
            if column and str(column.index) in used["misread"] and old == mark:
                continue
            if taken and (mark == old or (taken == old and taken not in mark)):
                continue
            name = _quote(column) if column else f"column {_letter(int(index))}"
            text = f"In {name}, {_tell_figures(int(index), found['rows'])}"
            example = found["example"]
            if taken:
                ways = {read_figure(example, some) for some in _MARKS}
                text += (
                    f' with only one mark, such as "{example}". It cannot be known if '
                    f"it is {max(ways):g} or {min(ways):g}, and the script takes "
                    f"{read_figure(example, taken):g}."
                )
            else:
                is_one = len(found["rows"]) == 1
                wrong = f"read {'it as a number' if is_one else 'them as numbers'}"
                is_other = mark in _MARKS and old in _MARKS and mark != old
                if is_other:
                    wrong = "read them well"
                text += f", and the script does not {wrong}."
                if mark == COMMA:
                    text += f' Their decimal mark is the comma, as in "{example}".'
                if is_other:
                    text += f" In the file before it was the {_MARKS[old]}."
            lines = self._usage.find_name(column) if column else ()
            self._add(Kind.TEXT, text, lines, is_sure=not taken)

    def _is_only_sheet(self, sheet: SheetChange) -> bool:
        keys = {column.key for column in sheet.before.columns}
        known = {s.before.sheet for s in self._change.sheets}
        others = [s.after for s in self._change.sheets] + self._change.new_sheets
        return not any(
            len(keys & {column.key for column in form.columns}) > len(keys) * 0.8
            for form in others
            if form is not sheet.after and form.sheet not in known
        )

    def _review_table(self) -> None:
        columns = [self._before["columns"], self._after["columns"]]
        names = [[simplify(name) for name in some] for some in columns]
        if sorted(names[0]) == sorted(names[1]):
            return
        for text, some, others in (
            ("has a new column", 1, 0),
            ("does not have the column", 0, 1),
        ):
            for name, key in zip(columns[some], names[some], strict=True):
                if key not in names[others] and key not in self.told_names:
                    text = f'The table of the script {text} "{clean(name)}".'
                    self._add(Kind.TABLE, text)


class _Columns:
    def __init__(
        self, judge: _Judge, sheet: SheetChange, used: dict, read: dict | None
    ):
        self._judge = judge
        self._usage = judge._usage
        self._sheet = sheet
        self._used = {int(index): names for index, names in used["columns"].items()}
        self._rows = used
        self._read = read
        self._now = (
            {int(index): names for index, names in read["columns"].items()}
            if read
            else {}
        )
        self._pairs = {pair.before.index: pair for pair in sheet.pairs}
        self._columns = {column.index: column for column in sheet.before.columns}
        self._new_columns = {column.index: column for column in sheet.after.columns}
        self._expected: dict[int, int] = {}

    def review(self) -> None:
        for index in sorted(self._used):
            self._review_column(index)
        self._tell_unused()
        if self._read is None:
            self._review_unused()
            self._review_places()
            return
        self._review_reading()
        if all(target in self._now for target in self._expected.values()):
            self._review_rows()

    def _review_column(self, index: int) -> None:
        column = self._columns.get(index)
        if column is None:
            text = f"The script uses column {_letter(index)}, which has no name."
            self._judge._add(Kind.LIMIT, text, is_sure=False)
            return
        found = self._find_same_name(column)
        if found:
            self._review_writing(column, found)
            self._expect(column, found)
            return
        lines = self._find_lines(column)
        pair = self._pairs.get(index)
        if pair is None:
            text = f"{_quote(column)} is gone."
            if self._sheet.is_other_report:
                text = f"{_quote(column)} was not found: it may be another report."
            same = next((s for c, s in self._sheet.candidates if c is column), [])
            if same:
                names = " and ".join(_quote(other) for other in same)
                text = f"{text[:-1]}, and {names} has the same texts."
            elif found := _find_most_alike(column, self._sheet.new):
                other, likeness = found
                text += f" The most alike new name is {_quote(other)} ({likeness:.0%})."
                text += " Check if it is the same data."
            self._judge._add(Kind.GONE, text, lines)
            return
        self._review_pair(pair, lines)

    def _tell_table_name(self, pair: Pair, lines: list[int]) -> None:
        text = f"{tell_names(pair.before, pair.after)}{_tell_texts(pair)}"
        text += f"{IN_TABLE}."
        self._judge._add(Kind.TABLE_NAME, text, lines, is_clear=pair.is_sure)
        self._judge.told_names.update(_name_in_table(pair))

    def _review_pair(self, pair: Pair, lines: list[int]) -> None:
        text = f"{_quote(pair.before)} is now {_quote(pair.after)}"
        is_broken = self._read is None and self._is_named(pair.before)
        if pair.doubt is Doubt.OTHER_PERIOD or _has_other_school_year(pair):
            if self._slides(pair):
                text += ", and the other periods are also there."
                self._judge._add(Kind.PERIOD, text, lines, is_sure=is_broken)
            elif is_broken and self._usage.find_name(pair.before):
                self._judge._add(Kind.PERIOD, text + ".", lines)
            else:
                self._judge.harmless.append(f"{text}: only the period is another one.")
        elif pair.doubt is Doubt.REPEATED:
            text = f"There are not as many columns called {_quote(pair.before)}."
            self._judge._add(Kind.CONTENT, text, lines, is_sure=False)
        elif pair.doubt is Doubt.OTHER_TEXTS:
            text = f"{_quote(pair.after)} has other texts{_tell_texts(pair)}."
            self._judge._add(Kind.CONTENT, text, lines, is_sure=False)
        elif (names := _name_in_table(pair)) and (
            self._judge.table_names.get(names[0]) == names[1]
        ):
            self._tell_table_name(pair, lines)
        elif pair.doubt and self._read is not None and self._knows(pair):
            self._judge.harmless.append(f"{text}: the script has both names.")
        elif pair.doubt:
            text = tell_names(pair.before, pair.after)
            text += f"{_tell_texts(pair)}. Check that it is the same data."
            self._judge._add(Kind.NAME, text, lines, is_sure=is_broken)
        elif pair.before.written != pair.after.written and is_broken:
            text = f"{tell_names(pair.before, pair.after)}{_tell_texts(pair)}."
            self._judge._add(Kind.NAME, text, lines, is_clear=True)
        self._expect(pair.before, pair.after)

    def _review_writing(self, column: Column, found: Column) -> None:
        if self._read is None and column.written != found.written:
            lines = self._usage.find_name(column)
            text = f"{tell_names(column, found)}."
            self._judge._add(Kind.NAME, text, lines, is_clear=True)

    def _expect(self, before: Column, after: Column) -> None:
        self._expected[before.index] = after.index

    def _find_same_name(self, column: Column) -> Column | None:
        if not self._usage.find_name(column):
            return None
        for take in (lambda c: c.exact_key, lambda c: simplify(c.names[-1])):
            groups = [
                [c for c in form.columns if c.names and take(c) == take(column)]
                for form in (self._sheet.before, self._sheet.after)
            ]
            if all(len(group) == 1 for group in groups):
                found = groups[1][0]
                pair = self._pairs.get(column.index)
                is_same = pair and pair.after is found
                return None if is_same and not pair.is_sure else found
        return None

    def _slides(self, pair: Pair) -> bool:
        others = [c for c in self._sheet.before.columns if c.key == pair.before.key]
        for n, (name, new) in enumerate(
            zip(pair.before.names, pair.after.names, strict=False)
        ):
            siblings = {c.names[n] for c in others if len(c.names) > n} - {name}
            if hide_years(name) == hide_years(new):
                siblings = {s for s in siblings if hide_years(s) == hide_years(name)}
            if name != new and siblings:
                return True
        names = [
            {column.exact_key for column in form.columns}
            for form in (self._sheet.before, self._sheet.after)
        ]
        return pair.before.exact_key in names[1] or pair.after.exact_key in names[0]

    def _knows(self, pair: Pair) -> bool:
        old = {column.exact_key for column in self._sheet.before.columns}
        return pair.after.exact_key not in old and self._usage.tells_apart(
            pair.before, pair.after
        )

    def _is_named(self, column: Column) -> bool:
        return bool(
            self._usage.find_name(column)
            or self._usage.find_name_without_period(column)
        )

    def _find_lines(self, column: Column) -> list[int]:
        return (
            self._usage.find_name(column)
            or self._usage.find_name_without_period(column)
            or self._find_position(column)
        )

    def _find_position(self, column: Column) -> list[int]:
        lines = self._usage.find_position(column)
        return lines if len(lines) == 1 else []

    def _review_unused(self) -> None:
        for index, column in self._columns.items():
            lines = self._usage.find_name(column)
            if index in self._used or not lines:
                continue
            if found := self._find_same_name(column):
                self._review_writing(column, found)
                continue
            pair = self._pairs.get(index)
            if pair is None:
                text = f"{_quote(column)} is gone. The table does not depend on it."
                self._judge._add(Kind.GONE, text, lines)
            elif column.written != pair.after.written:
                text = f"{tell_names(column, pair.after)}."
                self._judge._add(Kind.NAME, text, lines, is_clear=pair.is_sure)

    def _review_places(self) -> None:
        for index, target in self._expected.items():
            if index == target:
                continue
            column, after = self._columns[index], self._new_columns[target]
            text = f"{_quote(column)} moved from {column.letter} to {after.letter}"
            if self._is_named(column):
                text += ": the script looks for it by its name."
                self._judge.harmless.append(text)
            else:
                text += ", and the script can be looking for it by its place."
                lines = self._find_position(column)
                pair = self._pairs.get(index)
                self._judge._add(
                    Kind.PLACE,
                    text,
                    lines,
                    is_sure=False,
                    is_clear=bool(pair and pair.is_sure),
                )

    def _tell_unused(self) -> None:
        end = ": the script does not use it."
        for column in self._sheet.gone:
            if column.index not in self._used and not self._is_named(column):
                self._judge.harmless.append(f"{_quote(column)} is gone{end}")
        for pair in self._sheet.renamed:
            if pair.before.index not in self._used and not self._is_named(pair.before):
                text = f"{_quote(pair.before)} is now {_quote(pair.after)}{end}"
                self._judge.harmless.append(text)

    def _review_reading(self) -> None:
        for index, target in self._expected.items():
            column, after = self._columns[index], self._new_columns[target]
            if target in self._now:
                table_names = self._judge.table_names
                before = [
                    table_names.get(simplify(name), name) for name in self._used[index]
                ]
                if _is_other_effect(before, self._now[target]):
                    text = f"{_quote(after)} goes to another column of the table."
                    self._judge._add(Kind.TABLE, text, self._find_lines(column))
                elif index != target:
                    text = (
                        f"{_quote(column)} moved from {column.letter} to {after.letter}"
                    )
                    text += ", and the script finds it."
                    self._judge.harmless.append(text)
                continue
            now = self._new_columns.get(index)
            text = f"{_quote(column)} moved from {column.letter} to {after.letter}"
            if index != target and index in self._now and now:
                text += f", and the script now takes {_quote(now)}"
            elif index == target:
                text = f"The script does not use {_quote(after)} any more"
            pair = self._pairs.get(index)
            self._judge._add(
                Kind.PLACE,
                f"{text}.",
                self._find_lines(column),
                is_clear=index != target and bool(pair and pair.is_sure),
            )
        moved = {i for i, target in self._expected.items() if target not in self._now}
        for index in self._now.keys() - set(self._expected.values()) - moved:
            if index in self._used and index not in self._expected:
                continue
            now = self._new_columns.get(index)
            name = _quote(now) if now else f"column {_letter(index)}"
            text = f"The script now uses {name}, which it did not use before."
            self._judge._add(Kind.TABLE, text)

    def _review_rows(self) -> None:
        start, end = (
            f"The script leaves out {{}} at the {side} of the data." for side in _SIDES
        )
        for key, text, is_sure in (
            ("unused_first_rows", start, False),
            ("unused_last_rows", end, False),
            ("header_as_data", "The script takes {} of the header as data.", True),
        ):
            more = self._read[key] - self._rows[key]
            if more > 0:
                rows = f"{more} row{'' if more == 1 else 's'}"
                self._judge._add(Kind.ROWS, text.format(rows), is_sure=is_sure)


def _find_limit(sheet: SheetChange) -> str | None:
    for form in (sheet.before, sheet.after):
        if not form.is_table or not form.has_header:
            return "it has no header to compare its columns."
    return None


def _find_most_alike(
    column: Column, others: list[Column]
) -> tuple[Column, float] | None:
    name = simplify(shorten_school_years(column.name))
    if any(simplify(shorten_school_years(other.name)) == name for other in others):
        return None
    likeness = [
        SequenceMatcher(None, column.key, other.key, autojunk=False).ratio()
        for other in others
    ]
    best = max(likeness, default=0)
    return (others[likeness.index(best)], best) if best >= _ALIKE_NAME else None


def _has_other_school_year(pair: Pair) -> bool:
    if pair.doubt not in (Doubt.OTHER_NAME, Doubt.OTHER_WORDS):
        return False
    before, after = (
        simplify(shorten_school_years(" ".join(column.names)))
        for column in (pair.before, pair.after)
    )
    return before == after


def _get_used(answer: dict, sheet: SheetChange) -> dict:
    return (answer["sheets"].get(sheet.before.sheet) or {}).get("columns", {})


def _name_in_table(pair: Pair) -> tuple[str, str] | None:
    if pair.doubt in (Doubt.OTHER_PERIOD, Doubt.OTHER_TEXTS, Doubt.REPEATED):
        return None
    if not pair.before.names or not pair.after.names:
        return None
    before, after = (simplify(c.names[-1]) for c in (pair.before, pair.after))
    return (before, after) if before != after else None


def _is_other_effect(before: list[str], after: list[str]) -> bool:
    if _WHOLE in (before, after):
        return False
    return {simplify(name) for name in before} != {simplify(name) for name in after}


def _tell_texts(pair: Pair) -> str:
    if not pair.texts:
        return ""
    return f" ({pair.texts.count:,} of {pair.texts.total:,} texts are the same)"


def _tell_figures(index: int, rows: list[int]) -> str:
    cells = [f"{_letter(index)}{row}" for row in rows[:_MAX_CELLS]]
    if more := len(rows) - len(cells):
        cells.append(f"{more:,} more")
    *first, last = cells
    where = f"{', '.join(first)} and {last}" if first else last
    count = f"{len(rows):,} figure{' is' if len(rows) == 1 else 's are'}"
    return f"{count} saved as text ({where})"


def _quote(column: Column) -> str:
    return f'"{column.name}"'


def _letter(index: int) -> str:
    return Column(index, ()).letter


__all__ = ["Check", "Finding", "Kind", "ScriptError", "Verdict", "check_script"]
