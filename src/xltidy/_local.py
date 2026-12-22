"""Run a recipe in a separate process on this computer.

This is not isolation: the recipe can do anything the user can. The process only keeps
the environment variables away from it, where keys usually are, and can be stopped.
"""

import os
import signal
import subprocess
import sys
import tempfile

from xltidy._process import exchange

# What Python needs to start and to find the temporary folder.
_ENVIRONMENT = ("SYSTEMROOT", "TMPDIR", "TEMP", "TMP")


def run_locally(request: bytes, timeout: float) -> tuple[bytes, str]:
    # The same places to import from, but never the current folder.
    path = [entry for entry in sys.path if os.path.isabs(entry)]
    code = f"import sys; sys.path[:] = {path!r}; import xltidy._program as p; p.main()"
    environment = {key: os.environ[key] for key in _ENVIRONMENT if key in os.environ}
    with tempfile.TemporaryDirectory() as folder:
        process = subprocess.Popen(
            [sys.executable, "-I", "-B", "-c", code],
            stdin=subprocess.PIPE,
            stdout=subprocess.PIPE,
            stderr=subprocess.PIPE,
            env=environment,
            cwd=folder,
            # Its own group, to stop also what the recipe starts.
            start_new_session=True,
        )

        try:
            return exchange(process, request, timeout, lambda: _stop(process))
        finally:
            # Also when the user presses Ctrl+C.
            _stop(process)
            process.wait()


def _stop(process: subprocess.Popen) -> None:
    if hasattr(os, "killpg"):
        try:
            # The group can still have processes after the first one ends.
            os.killpg(process.pid, signal.SIGKILL)
        except (ProcessLookupError, PermissionError):
            pass  # Nothing is left.
    else:
        process.kill()
