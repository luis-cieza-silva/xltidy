"""Run a recipe in a Docker container, isolated from the user's computer.

A recipe is code written by a model that read an untrusted file, so it could be
malicious. The container has no network and sees no folder of the user.
"""

import hashlib
import io
import shutil
import subprocess
import tarfile
import uuid
from collections.abc import Callable
from importlib.metadata import version
from pathlib import Path

from xltidy._process import RunError, clean, exchange

_MEMORY = "2g"
_MAX_PROCESSES = 64

_IMAGE = "xltidy-runner"
_LIBRARIES = ("openpyxl", "et_xmlfile", "xlrd")
_DOCKERFILE = """\
FROM python:3.12-slim
COPY requirements.txt /
RUN pip install --no-cache-dir --no-deps -r /requirements.txt
COPY xltidy /usr/local/lib/python3.12/site-packages/xltidy
ENTRYPOINT ["python", "-I", "-B", "-m", "xltidy._program"]
"""


def run_in_docker(
    request: bytes, timeout: float, notify: Callable[[str], None]
) -> tuple[bytes, str]:
    _require_docker()
    return _run_container(_prepare_image(notify), request, timeout)


def _require_docker() -> None:
    hint = "Without --docker, the recipe runs on this computer without isolation."
    if shutil.which("docker") is None:
        raise RunError(f"Docker is not installed. {hint}")
    if _docker("version", "--format", "{{.Server.Version}}").returncode != 0:
        raise RunError(f"Docker is not running. Start it and try again. {hint}")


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
        details = clean(build.stderr.decode(errors="replace"))[-2_000:]
        raise RunError(f"The Docker image could not be built.\n{details}")
    return image


def _new_name() -> str:
    return f"xltidy-{uuid.uuid4().hex}"


def _run_container(image: str, request: bytes, timeout: float) -> tuple[bytes, str]:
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
    process = subprocess.Popen(
        command,
        stdin=subprocess.PIPE,
        stdout=subprocess.PIPE,
        stderr=subprocess.PIPE,
    )
    try:
        output, errors = exchange(
            process, request, timeout, lambda: _docker("kill", name)
        )
        killed = _docker("inspect", "--format", "{{.State.OOMKilled}}", name)
        if killed.stdout.startswith(b"true"):
            raise RunError(
                f"The recipe needed more than the {_MEMORY} of memory allowed."
            )
        return output, errors
    finally:
        # The client goes first: it can be blocked, waiting for someone to read its
        # output, and Docker would wait for it. This also runs after Ctrl+C.
        process.kill()
        process.wait()
        _docker("rm", "--force", name)
