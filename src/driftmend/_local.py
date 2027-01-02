"""Run a program in a separate process on this computer.

This is not isolation: the program can do anything the user can. The process only keeps
the environment variables away from it, where keys usually are, and can be stopped.
"""

import os
import signal
import subprocess
import sys
import tempfile

from driftmend._process import exchange

_ENVIRONMENT = ("SYSTEMROOT", "TMPDIR", "TEMP", "TMP")


def run_locally(
    program: str, request: bytes, timeout: float, folder: str | None = None
) -> tuple[bytes, str]:
    # The same places to import from, but never the current folder.
    path = [entry for entry in sys.path if os.path.isabs(entry)]
    code = f"import sys\nsys.path[:] = {path!r}\n{program}"
    environment = {key: os.environ[key] for key in _ENVIRONMENT if key in os.environ}
    with tempfile.TemporaryDirectory() as empty:
        process = subprocess.Popen(
            [sys.executable, "-I", "-B", "-c", code],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            env=environment,
            cwd=folder or empty,
            start_new_session=True,
        )

        try:
            return exchange(process, request, timeout, lambda: _stop(process))
        finally:
            _stop(process)
            process.wait()


def _stop(process: subprocess.Popen) -> None:
    if hasattr(os, "killpg"):
        try:
            os.killpg(process.pid, signal.SIGKILL)
        except (ProcessLookupError, PermissionError):
            pass
    else:
        process.kill()
