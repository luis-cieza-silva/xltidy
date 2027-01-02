"""Use driftmend from Python: in an ETL or in a notebook."""

import hashlib
import io
import re
import runpy
import sys
from collections.abc import Callable
from dataclasses import replace
from functools import cached_property
from pathlib import Path
from typing import TYPE_CHECKING

from rich.console import Console

from driftmend._script import FUNCTION, show_index
from driftmend.check import TIMEOUT
from driftmend.delivery import accept, run_script
from driftmend.explain_run import explain_run
from driftmend.function import FunctionError, Source, find_script, read_function
from driftmend.human import Screen
from driftmend.outcome import Run
from driftmend.repair import name_forms_file
from driftmend.state import FOLDER, write_whole

if TYPE_CHECKING:
    import pandas as pd

_WIDTH = 10_000


class Result:
    """What happened with a file. Print it to know what changed and what to do."""

    def __init__(
        self,
        run: Run,
        file: Path,
        script: Path,
        root: Path | None,
        function: Callable | None = None,
        source: Source | None = None,
    ):
        self._run = _use_own_lines(run, source) if source else run
        self._file = file
        self._script = script
        self._root = root
        self._function = function
        self._source = source

    @property
    def ok(self) -> bool:
        """Tell whether the table was delivered. If not, `out` does not change."""
        return self._run.is_delivered

    @cached_property
    def table(self) -> "pd.DataFrame":
        """Return the table as your function makes it, with its types."""
        if not self.ok:
            raise ValueError(f"There is no table to use.\n{self}")
        function = self._function or _load(self._script)
        table = function(str(self._file))
        made = show_index(table).to_csv(index=False, lineterminator="\n")
        checked = self._run.table_hash
        if out := self._run.out:
            checked = hashlib.sha256(Path(out).read_bytes()).hexdigest()
        if hashlib.sha256(made.encode()).hexdigest() != checked:
            raise ValueError(
                "The table is not the one that was checked. The function or the files "
                "changed after that: use drm.run again."
            )
        return table

    def accept(self) -> "Result":
        """Deliver the table that was stopped, after you reviewed it."""
        run = accept(self._script, root=self._root)
        return Result(
            run, self._file, self._script, self._root, self._function, self._source
        )

    def __str__(self) -> str:
        text = io.StringIO()
        console = Console(
            file=text,
            width=_WIDTH,
            highlight=False,
            force_jupyter=False,
            color_system=None,
        )
        source = self._source
        page = (
            explain_run(self._run, f"{source.name}()", source.place)
            if source
            else explain_run(self._run, in_python=True)
        )
        Screen(console).show_page(page)
        return "\n".join(line.rstrip() for line in text.getvalue().split("\n")).strip()

    __repr__ = __str__


def run(
    transform: Callable | str | Path,
    *,
    file: str | Path,
    out: str | Path | None = None,
    fix: bool = False,
    accept_doubts: bool = False,
    earlier: str | Path | None = None,
    state: str | Path | None = None,
    timeout: float = TIMEOUT,
) -> Result:
    """Return the table of an Excel file, only if it can be trusted.

    transform: your function. It takes the path of the Excel file and returns the table,
        a pandas DataFrame. It can also be the path of a .py file with transform(path).
    file: the new Excel file.
    out: the CSV file where the table is saved. If something is wrong, it stays as it
        was. Without it, nothing is saved there: use result.table.
    fix: repair the script if what changed is clear. Only for a .py file.
    accept_doubts: deliver the table also if it is not sure.
    earlier: a folder with the files of before, for the first time.
    state: the folder where the files to compare with are kept. Without it, .driftmend
        next to your code.
    """
    file = Path(file)
    out = None if out is None else Path(out)
    root = Path(state) if state else None
    options = {
        "accept_doubts": accept_doubts,
        "earlier": Path(earlier) if earlier else None,
        "timeout": timeout,
    }
    if isinstance(transform, str | Path):
        script = Path(transform)
        if script.suffix != ".py":
            raise FunctionError(
                f'"{script.name}" is not a .py file. If your code is in a notebook, '
                "give the function itself: drm.run(my_function, ...)."
            )
    else:
        script = find_script(transform)
    if script:
        run = run_script(script, file, out, root=root, fix=fix, **options)
        return Result(run, file, script, root)
    source = read_function(transform)
    if fix:
        raise FunctionError(
            f"fix only repairs a .py file, in a function called {FUNCTION}. "
            f"{source.name} is in another place, and driftmend does not change it."
        )
    root = (root or source.folder / FOLDER) / "functions"
    script = root / f"{source.name}.py" / "source" / f"{source.name}.py"
    script.parent.mkdir(parents=True, exist_ok=True)
    write_whole(script, source.text.encode())
    run = run_script(script, file, out, root=root, folder=source.folder, **options)
    return Result(run, file, script, root, transform, source)


def _load(script: Path) -> Callable:
    script = script.resolve()
    sys.modules.pop(Path(name_forms_file(script)).stem, None)
    sys.path.insert(0, str(script.parent))
    try:
        return runpy.run_path(str(script))[FUNCTION]
    finally:
        sys.path.remove(str(script.parent))


def _use_own_lines(run: Run, source: Source) -> Run:
    def change(error):
        return error and replace(error, line=source.lines.get(error.line))

    def change_text(match: re.Match) -> str:
        line = source.lines.get(int(match[1]))
        return f" in line {line}" if line else ""

    check = run.check
    if check:
        findings = [
            replace(
                found,
                lines=tuple(source.lines[n] for n in found.lines if n in source.lines),
            )
            for found in check.findings
        ]
        problem = check.problem and re.sub(
            r" in line (\d+)", change_text, check.problem
        )
        check = replace(
            check, findings=findings, error=change(check.error), problem=problem
        )
    broken = [replace(some, error=change(some.error)) for some in run.broken]
    return replace(run, check=check, broken=broken)
