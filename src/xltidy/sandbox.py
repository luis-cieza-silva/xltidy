"""Run a recipe in a Docker container, isolated from the user's computer.

A recipe is code written by a model that read an untrusted file, so it could be
malicious. It never runs outside the container, and what comes out is not trusted.
"""

import hashlib
import io
import json
import shutil
import subprocess
import tarfile
import threading
import uuid
from collections.abc import Callable
from importlib.metadata import version
from pathlib import Path
from typing import IO

from xltidy._in_container import pack_request
from xltidy.result import InvalidResultError, Result

TIMEOUT = 120
_MEMORY = "2g"
_MAX_PROCESSES = 64
_MAX_OUTPUT = 200_000_000
_MAX_ERROR_OUTPUT = 20_000
_CHUNK = 65_536

_IMAGE = "xltidy-runner"
_LIBRARIES = ("openpyxl", "et_xmlfile", "xlrd")
_DOCKERFILE = """\
FROM python:3.12-slim
COPY requirements.txt /
RUN pip install --no-cache-dir --no-deps -r /requirements.txt
COPY xltidy /usr/local/lib/python3.12/site-packages/xltidy
ENTRYPOINT ["python", "-I", "-B", "-m", "xltidy._in_container"]
"""

_FAILURES = {
    "unreadable": "{message}",
    "unexpected_file": "The file is not what the recipe expects. {message}",
    "invalid_result": "The recipe returned an invalid result. {message}",
    "crashed": "The recipe failed.\n{message}",
    "no_memory": f"The recipe needed more than the {_MEMORY} of memory allowed.",
}


class SandboxError(Exception):
    """The recipe did not give a result. The message is meant for the user."""


def run_recipe(
    workbook: Path,
    recipe: Path,
    *,
    timeout: float = TIMEOUT,
    notify: Callable[[str], None] = lambda message: None,
) -> Result:
    """Run the recipe on the workbook and return its result, already validated."""
    request = pack_request(workbook.name, recipe.read_bytes(), workbook.read_bytes())
    _require_docker()
    image = _prepare_image(notify)
    return _read_answer(_run_container(image, request, timeout))


def _require_docker() -> None:
    never = "xltidy never runs a recipe without Docker."
    if shutil.which("docker") is None:
        raise SandboxError(f"Docker is not installed. {never}")
    if _docker("version", "--format", "{{.Server.Version}}").returncode != 0:
        raise SandboxError(f"Docker is not running. Start it and try again. {never}")


def _docker(*arguments: str, data: bytes | None = None) -> subprocess.CompletedProcess:
    return subprocess.run(["docker", *arguments], input=data, capture_output=True)


def _prepare_image(notify: Callable[[str], None]) -> str:
    """Return the image for this version of xltidy, building it if needed."""
    package = Path(__file__).parent
    files = {
        "Dockerfile": _DOCKERFILE.encode(),
        "requirements.txt": "".join(
            f"{library}=={version(library)}\n" for library in _LIBRARIES
        ).encode(),
    } | {
        f"xltidy/{path.name}": path.read_bytes()
        for path in sorted(package.glob("*.py"))
    }
    # The tag changes with the content, so an old image is never used by mistake.
    digest = hashlib.sha256()
    for name, content in files.items():
        digest.update(f"{name}\0{len(content)}\0".encode() + content)
    image = f"{_IMAGE}:{digest.hexdigest()[:16]}"
    if _docker("image", "inspect", image).returncode == 0:
        return image

    notify("Building the Docker image that runs recipes. The first time takes longer.")
    context = io.BytesIO()
    with tarfile.open(fileobj=context, mode="w") as archive:
        for name, content in files.items():
            entry = tarfile.TarInfo(name)
            entry.size = len(content)
            entry.mode = 0o644
            archive.addfile(entry, io.BytesIO(content))
    build = _docker("build", "--quiet", "--tag", image, "-", data=context.getvalue())
    if build.returncode != 0:
        details = _clean(build.stderr.decode(errors="replace"))[-2_000:]
        raise SandboxError(f"The Docker image could not be built.\n{details}")
    return image


def _new_name() -> str:
    return f"xltidy-{uuid.uuid4().hex}"


def _run_container(image: str, request: bytes, timeout: float) -> bytes:
    name = _new_name()
    command = [
        *("docker", "run", "--interactive", "--name", name),
        # The image was just checked, so never look for it on the internet.
        *("--pull", "never"),
        # No network, no privileges, and nothing of the user's computer.
        *("--network", "none", "--ipc", "none"),
        *("--user", "65534:65534", "--cap-drop", "ALL"),
        *("--security-opt", "no-new-privileges"),
        # Only a small temporary folder in memory can be written.
        *("--read-only", "--tmpfs", "/tmp:rw,noexec,nosuid,nodev,size=512m"),
        *("--memory", _MEMORY, "--memory-swap", _MEMORY),
        *("--pids-limit", str(_MAX_PROCESSES), "--cpus", "2"),
        # Docker would otherwise save the output on disk without a limit.
        *("--log-driver", "none"),
        image,
    ]
    timed_out = threading.Event()

    def stop() -> None:
        timed_out.set()
        _docker("kill", name)

    process = subprocess.Popen(
        command,
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )
    timer = threading.Timer(timeout, stop)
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
                raise SandboxError(
                    f"The recipe returned more than the {_MAX_OUTPUT // 10**6} MB "
                    "allowed."
                )
        process.wait()
        if timed_out.is_set():
            raise SandboxError(
                f"The recipe was stopped after {timeout:g} seconds without finishing."
            )
        for helper in helpers:
            helper.join()
        if _docker(
            "inspect", "--format", "{{.State.OOMKilled}}", name
        ).stdout.startswith(b"true"):
            raise SandboxError(_FAILURES["no_memory"])
        if not output:
            details = _clean(errors.decode(errors="replace")).strip()[-2_000:]
            raise SandboxError(f"The recipe stopped without a result.\n{details}")
        return bytes(output)
    finally:
        timer.cancel()
        # The client goes first: it can be blocked, waiting for someone to read its
        # output, and Docker would wait for it. This also runs after Ctrl+C.
        process.kill()
        process.wait()
        _docker("rm", "--force", name)


def _send(stream: IO[bytes], request: bytes) -> None:
    try:
        with stream:
            stream.write(request)
    except OSError:
        pass  # The container stopped before reading everything.


def _keep_start(stream: IO[bytes], kept: bytearray) -> None:
    """Read everything, so the container does not block, but keep only the start."""
    while chunk := stream.read1(_CHUNK):
        kept += chunk[: max(0, _MAX_ERROR_OUTPUT - len(kept))]


def _read_answer(output: bytes) -> Result:
    """Turn the output of the container into a result. The output is not trusted."""
    first_line, _, content = output.partition(b"\n")
    try:
        outcome = json.loads(first_line)
        status, message = outcome["status"], str(outcome.get("message", ""))
        if status != "ok":
            text = _FAILURES[status].format(message=_clean(message))
            raise SandboxError(text.strip())
        return Result.from_json(content.decode())
    except InvalidResultError as error:
        message = _FAILURES["invalid_result"].format(message=_clean(str(error)))
        raise SandboxError(message) from error
    except (ValueError, KeyError, TypeError, AttributeError, RecursionError) as error:
        raise SandboxError("The recipe returned something unreadable.") from error


def _clean(text: str) -> str:
    """Remove control characters, which could change what the terminal shows."""
    return "".join(c for c in text if c == "\n" or c.isprintable())
