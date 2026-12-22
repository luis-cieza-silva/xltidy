"""Talk to the process that runs a recipe, without trusting it."""

import subprocess
import threading
from collections.abc import Callable
from typing import IO

_MAX_OUTPUT = 200_000_000
_MAX_ERROR_OUTPUT = 20_000
_CHUNK = 65_536


class RunError(Exception):
    """The recipe did not give a result. The message is meant for the user."""


def exchange(
    process: subprocess.Popen,
    request: bytes,
    timeout: float,
    stop: Callable[[], object],
) -> tuple[bytes, str]:
    """Send the request and return the output and the start of the errors.

    `stop` ends the process and everything it started. It is called if the time runs
    out. Whoever calls this cleans up, because it can also end with an error.
    """
    timed_out = threading.Event()

    def on_timeout() -> None:
        timed_out.set()
        stop()

    timer = threading.Timer(timeout, on_timeout)
    errors = bytearray()
    # Three streams at once: with only one, a full pipe would block the others.
    helpers = [
        threading.Thread(target=_send, args=(process.stdin, request), daemon=True),
        threading.Thread(
            target=_keep_start, args=(process.stderr, errors), daemon=True
        ),
    ]
    try:
        timer.start()
        for helper in helpers:
            helper.start()
        output = bytearray()
        while chunk := process.stdout.read1(_CHUNK):
            output += chunk
            if len(output) > _MAX_OUTPUT:
                raise RunError(
                    f"The recipe returned more than the {_MAX_OUTPUT // 10**6} MB "
                    "allowed."
                )
        process.wait()
        for helper in helpers:
            helper.join()
    finally:
        timer.cancel()
    if timed_out.is_set():
        raise RunError(
            f"The recipe was stopped after {timeout:g} seconds without finishing."
        )
    return bytes(output), clean(errors.decode(errors="replace")).strip()[-2_000:]


def _send(stream: IO[bytes], request: bytes) -> None:
    try:
        with stream:
            stream.write(request)
    except OSError:
        pass  # The process stopped before reading everything.


def _keep_start(stream: IO[bytes], kept: bytearray) -> None:
    """Read everything, so the process does not block, but keep only the start."""
    while chunk := stream.read1(_CHUNK):
        kept += chunk[: max(0, _MAX_ERROR_OUTPUT - len(kept))]


def clean(text: str) -> str:
    """Remove control characters, which could change what the terminal shows."""
    return "".join(c for c in text if c == "\n" or c.isprintable())
