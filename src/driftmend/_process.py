"""Talk to a process that runs other code, without trusting it."""

import subprocess
import threading
from collections.abc import Callable
from typing import IO

_MAX_OUTPUT = 200_000_000
_MAX_ERROR_OUTPUT = 20_000
_CHUNK = 65_536


class RunError(Exception):
    pass


def exchange(
    process: subprocess.Popen,
    request: bytes,
    timeout: float,
    stop: Callable[[], object],
) -> tuple[bytes, str]:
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
                    f"The program returned more than the {_MAX_OUTPUT // 10**6} MB "
                    "allowed."
                )
        process.wait()
        for helper in helpers:
            helper.join()
    finally:
        timer.cancel()
    if timed_out.is_set():
        raise RunError(
            f"The program was stopped after {timeout:g} seconds without finishing."
        )
    return bytes(output), clean(errors.decode(errors="replace")).strip()[-2_000:]


def _send(stream: IO[bytes], request: bytes) -> None:
    try:
        with stream:
            stream.write(request)
    except OSError:
        pass


def _keep_start(stream: IO[bytes], kept: bytearray) -> None:
    while chunk := stream.read1(_CHUNK):
        kept += chunk[: max(0, _MAX_ERROR_OUTPUT - len(kept))]


def clean(text: str) -> str:
    return "".join(c for c in text if c == "\n" or c.isprintable())
