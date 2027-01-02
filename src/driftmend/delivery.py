"""Deliver the table of a script only if it can be trusted."""

import csv
import hashlib
import io
import math
import tempfile
import time
from collections.abc import Sequence
from dataclasses import asdict, replace
from datetime import UTC, datetime
from itertools import zip_longest
from pathlib import Path

from driftmend.check import (
    IN_TABLE,
    TIMEOUT,
    Guess,
    Made,
    Review,
    ScriptError,
    Verdict,
    review_script,
    settle,
)
from driftmend.compare import compare_files, compare_two, find_files, read_file
from driftmend.outcome import BrokenExample, LastDelivery, Outcome, Run
from driftmend.repair import (
    NotRepairable,
    Repair,
    read_forms,
    reads_as_it_is,
    write_repair,
)
from driftmend.run_view import render
from driftmend.state import KnownForm, State, write_whole

# Another sum can change the last digits.
_TOLERANCE = 1e-9


class StateError(Exception):
    pass


def run_script(
    script: Path,
    file: Path,
    out: Path | None,
    *,
    accept_doubts: bool = False,
    fix: bool = False,
    earlier: Path | None = None,
    root: Path | None = None,
    folder: Path | None = None,
    timeout: float = TIMEOUT,
) -> Run:
    if out:
        _find_out_problem(out)
    state = State(script, root)
    start = time.monotonic()
    run = Run(
        state.start_run(),
        Outcome.STOPPED,
        file.name,
        str(out.resolve()) if out else "",
        when=_now(),
        script_hash=_hash(script),
        folder=str(state.folder),
    )
    runner = _Runner(script, state, run.number, timeout, folder)
    if earlier:
        runner.learn(run, earlier, file)
    runner.decide(run, file, accept_doubts, fix)
    if run.outcome is Outcome.STOPPED and out and out.exists():
        run.last_delivery = _find_last_delivery(state.list_records(), run)
    run.seconds = round(time.monotonic() - start, 1)
    _save(state, run)
    return run


def accept(script: Path, *, root: Path | None = None) -> Run:
    state = State(script, root)
    pending = state.get_pending()
    if pending is None:
        raise StateError("There is no stopped table to accept.")
    data = pending.data
    if pending.table is None:
        raise StateError(
            "The last run stopped without a table, so there is nothing to accept."
        )
    if data["script_hash"] != _hash(script):
        raise StateError(
            "The script was edited after that table was made. Use run again."
        )
    if data["has_failed_examples"]:
        raise StateError(
            "The script does not read a file of before any more. Correct it so that it "
            "reads both, or delete the folder of that form if it does not matter."
        )
    if data["out"]:
        _find_out_problem(Path(data["out"]))
    table = pending.table.read_bytes()
    number = state.start_run()
    forms = {form.number: form for form in state.list_forms()}
    for form, path in pending.examples.items():
        state.set_example(form, number, forms[form].example.file, path.read_bytes())
    form = data["form"]
    if form is None:
        form = state.add_form(number, pending.file, table)
    state.set_last(form, number, pending.file)
    run = Run(
        number,
        Outcome.ACCEPTED,
        pending.file.name,
        data["out"],
        rows=_count_rows(table),
        is_new_form=data["form"] is None,
        left_out_index=tuple(data["left_out_index"]),
        has_table=True,
        when=_now(),
        script_hash=data["script_hash"],
        folder=str(state.folder),
    )
    _deliver(run, table)
    _save(state, run)
    state.clear_pending()
    return run


def confirm(script: Path, *, root: Path | None = None, timeout: float = TIMEOUT) -> Run:
    state = State(script, root)
    pending = state.get_pending()
    guesses = (
        [Guess(**guess) for guess in pending.data.get("guesses", [])] if pending else []
    )
    if not guesses:
        raise StateError("There is nothing to confirm.")
    if pending.data["script_hash"] != _hash(script):
        raise StateError("The script was edited after that run. Use run again.")
    if pending.data["out"]:
        _find_out_problem(Path(pending.data["out"]))
    start = time.monotonic()
    run = Run(
        state.start_run(),
        Outcome.STOPPED,
        pending.file.name,
        pending.data["out"],
        when=_now(),
        script_hash=pending.data["script_hash"],
        folder=str(state.folder),
    )
    _Runner(script, state, run.number, timeout).confirm(run, pending.file, guesses)
    run.seconds = round(time.monotonic() - start, 1)
    _save(state, run)
    return run


def undo(script: Path, *, root: Path | None = None) -> Run:
    state = State(script, root)
    version = state.get_last_version()
    if version is None:
        raise StateError("There is no repair to undo.")
    script = script.resolve()
    folder = state.folder / "versions" / f"{version.number:04}" / "before"
    for name, value in version.data["hashes"].items():
        path = script.parent / name
        if not path.exists() or _hash(path) != value:
            raise StateError(
                f"{name} was edited after the repair, so it is not changed. The one of "
                f"before is in {folder}."
            )
    number = state.start_run()
    # First the script, which does not work without the other file.
    for name in version.data["hashes"]:
        path = script.parent / name
        if name in version.files:
            write_whole(path, version.files[name].read_bytes())
        else:
            path.unlink()
    state.remove_form(version.data["form"])
    state.clear_pending()
    state.mark_undone(version)
    run = Run(
        number,
        Outcome.UNDONE,
        version.data["file"],
        "",
        changed=list(version.data["hashes"]),
        when=_now(),
        script_hash=_hash(script),
        folder=str(state.folder),
    )
    _save(state, run)
    return run


class _Runner:
    def __init__(
        self,
        script: Path,
        state: State,
        number: int,
        timeout: float,
        folder: Path | None = None,
    ):
        self._folder = folder
        self._script = script
        self._state = state
        self._number = number
        self._timeout = timeout

    def decide(self, run: Run, file: Path, accept_doubts: bool, fix: bool) -> None:
        forms = self._state.list_forms()
        near, is_same = _find_nearest(forms, file)
        before = near.last.file if near else file
        review = self._review(before, file, forms)
        run.check = review.check
        run.compared_with = before.name if near else ""
        run.broken, others = _find_broken(forms, review.examples)
        table = review.after.table
        run.has_table = table is not None
        run.rows = _count_rows(table) if table is not None else None
        run.is_new_form = not is_same
        run.left_out_index = review.after.left_out
        is_good = review.check.verdict is Verdict.NOT_AFFECTED and not run.broken
        with_doubts = (
            accept_doubts
            and review.check.verdict is Verdict.NOT_SURE
            and not run.broken
        )
        if fix and not (is_good or with_doubts):
            try:
                self._repair(run, file, forms, near, review)
                return
            except NotRepairable as problem:
                run.repair_problem = str(problem)
        if table is None or not (is_good or with_doubts):
            run.guesses = self._find_guesses(run, file, forms, near, review)
            data = {
                "guesses": [asdict(guess) for guess in run.guesses],
                "script_hash": run.script_hash,
                "out": run.out,
                "form": near.number if near and is_same else None,
                "left_out_index": run.left_out_index,
                "has_failed_examples": any(b.error for b in run.broken),
            }
            self._state.set_pending(file, table, others, data)
            return
        run.outcome = Outcome.DELIVERED if near else Outcome.FIRST
        if is_good:
            self._keep(file, table, near if is_same else None)
        else:
            run.outcome = Outcome.WITH_DOUBTS
        _deliver(run, table)
        self._state.clear_pending()

    def confirm(self, run: Run, file: Path, guesses: list[Guess]) -> None:
        forms = self._state.list_forms()
        near, _ = _find_nearest(forms, file)
        review = self._review(near.last.file, file, forms, guesses)
        run.check = review.check
        run.compared_with = near.last.file.name
        run.broken, _ = _find_broken(forms, review.examples)
        try:
            self._repair(run, file, forms, near, review, guesses)
            run.guesses = guesses
        except NotRepairable as problem:
            run.repair_problem = str(problem)

    def _find_guesses(
        self,
        run: Run,
        file: Path,
        forms: list[KnownForm],
        near: KnownForm | None,
        review: Review,
    ) -> list[Guess]:
        if run.broken or near is None or review.check.verdict is not Verdict.AFFECTED:
            return []
        try:
            near, review = self._find_base(file, forms, near, review)
            if review.guesses:
                change = settle(review.change, review.guesses)
                write_repair(self._script, near.last.file, file, change, review.used)
        except NotRepairable:
            return []
        return review.guesses

    def _find_base(
        self,
        file: Path,
        forms: list[KnownForm],
        near: KnownForm | None,
        review: Review,
        confirmed: Sequence[Guess] = (),
    ) -> tuple[KnownForm | None, Review]:
        known = read_forms(self._script.resolve())
        if known and near:
            plain = [f for f in forms if reads_as_it_is(f.last.file, known)]
            base, _ = _find_nearest(plain, file)
            if base is None:
                raise NotRepairable("No file of the first form of the script is kept.")
            if base.number != near.number:
                review = self._review(base.last.file, file, forms, confirmed)
                return base, review
        return near, review

    def _repair(
        self,
        run: Run,
        file: Path,
        forms: list[KnownForm],
        near: KnownForm | None,
        review: Review,
        confirmed: Sequence[Guess] = (),
    ) -> None:
        script = self._script.resolve()
        near, review = self._find_base(file, forms, near, review, confirmed)
        if run.broken:
            raise NotRepairable("The script does not read a file of before.")
        if near is None or not review.check.is_clear:
            raise NotRepairable("What changed is not clear.")
        repair = write_repair(script, near.last.file, file, review.change, review.used)
        table = self._test(repair, near.last.file, file, forms, confirmed)
        if _hash(script) != run.script_hash:
            raise NotRepairable("The script was edited while it was being repaired.")
        self._write(repair, script, file, table)
        run.outcome = Outcome.REPAIRED
        run.changed = [script.name, repair.forms_name]
        run.script_hash = _hash(script)
        run.compared_with = near.last.file.name
        run.check = replace(
            review.check,
            findings=[
                replace(found, text=found.text.replace(IN_TABLE, ""))
                for found in review.check.findings
            ],
        )
        run.rows, run.has_table, run.is_new_form = _count_rows(table), True, True
        _deliver(run, table)
        self._state.clear_pending()

    def _test(
        self,
        repair: Repair,
        before: Path,
        file: Path,
        forms: list[KnownForm],
        confirmed: Sequence[Guess],
    ) -> bytes:
        script = self._script.resolve()
        with tempfile.TemporaryDirectory() as folder:
            copy = Path(folder, script.name)
            copy.write_bytes(repair.script)
            Path(folder, repair.forms_name).write_bytes(repair.forms)
            review = review_script(
                copy,
                before,
                file,
                [form.example.file for form in forms],
                confirmed=confirmed,
                folder=script.parent,
                timeout=self._timeout,
            )
        broken, _ = _find_broken(forms, review.examples)
        table = review.after.table
        if broken:
            raise NotRepairable(
                f"With the repair, {broken[0].file} is not read as it was."
            )
        if table is None or review.check.verdict is not Verdict.NOT_AFFECTED:
            raise NotRepairable(f"The repair did not pass its test. {_explain(review)}")
        return table

    def _write(self, repair: Repair, script: Path, file: Path, table: bytes) -> None:
        forms_file = script.parent / repair.forms_name
        before = {
            path.name: path.read_bytes()
            for path in (script, forms_file)
            if path.exists()
        }
        form = self._state.add_form(self._number, file, table)
        # First the script: undo puts them back in this order.
        written = {script: repair.script, forms_file: repair.forms}
        data = {
            "file": file.name,
            "form": form,
            "hashes": {
                path.name: hashlib.sha256(content).hexdigest()
                for path, content in written.items()
            },
        }
        self._state.add_version(self._number, before, data)
        write_whole(forms_file, repair.forms)
        write_whole(script, repair.script)

    def learn(self, run: Run, folder: Path, new: Path) -> None:
        paths = [p for p in find_files([folder]) if p.resolve() != new.resolve()]
        files = _sort(paths)
        run.left_out = [(path.name, problem) for path, problem in files if problem]
        nearest: dict[int, Path] = {}
        for path in [path for path, problem in files if not problem][::-1]:
            forms = [
                replace(form, last=replace(form.last, file=nearest[form.number]))
                if form.number in nearest
                else form
                for form in self._state.list_forms()
            ]
            near, is_same = _find_nearest(forms, path)
            review = self._review(near.last.file if near else path, path, forms)
            broken, _ = _find_broken(forms, review.examples)
            table = review.after.table
            is_good = review.check.verdict is Verdict.NOT_AFFECTED and not broken
            if table is None or not is_good:
                run.left_out.append((path.name, _explain(review)))
                continue
            run.earlier += 1
            run.first_earlier = run.first_earlier or path.name
            if is_same:
                nearest[near.number] = path
            else:
                nearest[self._keep(path, table, None)] = path

    def _review(
        self,
        before: Path,
        after: Path,
        forms: list[KnownForm],
        confirmed: Sequence[Guess] = (),
    ) -> Review:
        return review_script(
            self._script,
            before,
            after,
            [form.example.file for form in forms],
            confirmed=confirmed,
            folder=self._folder,
            timeout=self._timeout,
        )

    def _keep(self, file: Path, table: bytes, form: KnownForm | None) -> int:
        number = (
            form.number if form else self._state.add_form(self._number, file, table)
        )
        self._state.set_last(number, self._number, file)
        return number


def _deliver(run: Run, table: bytes) -> None:
    run.table_hash = hashlib.sha256(table).hexdigest()
    if run.out:
        out = Path(run.out)
        run.is_new_table = not out.exists()
        write_whole(out, table)


def _find_last_delivery(records: list[dict], run: Run) -> LastDelivery | None:
    stops = 1
    for record in reversed(records):
        if record["number"] >= run.number or record.get("out") != run.out:
            continue
        if record["outcome"] != Outcome.STOPPED:
            return LastDelivery(record["file"], record["when"], stops)
        stops += 1
    return None


def _find_nearest(forms: list[KnownForm], file: Path) -> tuple[KnownForm | None, bool]:
    if not forms:
        return None, False
    new = read_file(file, file.name)
    changes = []
    for form in forms:
        last = read_file(form.last.file, form.last.file.name)
        changes.append((compare_two(last, new), form))
    change, form = max(
        changes,
        key=lambda c: (not c[0].is_other_form, c[0].likeness, c[1].last.number),
    )
    return form, not change.is_other_form


def _find_broken(
    forms: list[KnownForm], made: list[Made]
) -> tuple[list[BrokenExample], dict[int, bytes]]:
    broken, tables = [], {}
    for form, result in zip(forms, made, strict=False):
        name = form.example.file.name
        if result.table is None:
            error = result.error or ScriptError("Error", "It gave no table.")
            broken.append(BrokenExample(form.number, name, error))
        elif text := find_difference(form.example.table.read_bytes(), result.table):
            broken.append(BrokenExample(form.number, name, difference=text))
            tables[form.number] = result.table
    return broken, tables


def find_difference(before: bytes, after: bytes) -> str:
    some, others = _read_rows(before), _read_rows(after)
    if some[:1] != others[:1]:
        names = [set(rows[0]) if rows else set() for rows in (some, others)]
        if gone := sorted(names[0] - names[1]):
            return f'It does not have the column "{gone[0]}".'
        if new := sorted(names[1] - names[0]):
            return f'It has a new column "{new[0]}".'
        return "Its columns are in another order."
    if len(some) != len(others):
        return f"It had {len(some) - 1:,} rows, and now it has {len(others) - 1:,}."
    for number, (row, other) in enumerate(zip(some, others, strict=True)):
        for name, value, new in zip_longest(some[0], row, other, fillvalue=""):
            if not _is_same_value(value, new):
                return f'Row {number:,}, "{name}": it was "{value}", now it is "{new}".'
    return ""


def _is_same_value(some: str, other: str) -> bool:
    if some == other:
        return True
    try:
        return math.isclose(float(some), float(other), rel_tol=_TOLERANCE)
    except ValueError:
        return False


def _read_rows(table: bytes) -> list[list[str]]:
    return list(csv.reader(io.StringIO(table.decode(), newline="")))


def _count_rows(table: bytes) -> int:
    return max(0, len(_read_rows(table)) - 1)


def _sort(paths: list[Path]) -> list[tuple[Path, str]]:
    by_name = {path.name: path for path in paths}
    comparison = compare_files(paths)
    return [
        (by_name[file.name], file.problem or "")
        for file in [*comparison.files, *comparison.problems]
    ]


def _explain(review: Review) -> str:
    check = review.check
    if check.problem:
        return check.problem
    if check.error:
        return f"{check.error.type}: {check.error.message}"
    if check.findings:
        return check.findings[0].text
    return "The table of another file of before is not the same."


def _save(state: State, run: Run) -> None:
    state.save_record(run.number, {**asdict(run), "text": render(run)})


def _find_out_problem(out: Path) -> None:
    if out.suffix.lower() != ".csv":
        raise StateError(f'The table is saved as CSV, and "{out.name}" is not .csv.')
    if not out.resolve().parent.is_dir():
        raise StateError(f'The folder of "{out}" does not exist.')


def _hash(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _now() -> str:
    return datetime.now(UTC).isoformat(timespec="seconds")
