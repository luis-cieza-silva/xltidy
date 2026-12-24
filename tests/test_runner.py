import contextlib
import json
import sys
import time

import pytest
from typer.testing import CliRunner

from xltidy import _docker, _process, cli
from xltidy.cli import app
from xltidy.recipe import Result, Table, Value
from xltidy.runner import RunError, _read_answer, run_recipe

from .test_program import RECIPE

VALID = Result([Table("data", [{"a": Value(1, "Data!A1")}])])


@pytest.fixture
def recipe(tmp_path):
    """Return a function that saves a recipe whose transform() has this body."""

    def _recipe(body):
        lines = "\n".join(f"    {line}" for line in body.splitlines())
        path = tmp_path / "recipe.py"
        path.write_text(f"def transform(book):\n{lines}\n")
        return path

    return _recipe


def test_answer_with_a_result():
    output = b'{"status": "ok"}\n' + VALID.to_json().encode()

    assert _read_answer(output) == VALID


@pytest.mark.parametrize(
    ("output", "message"),
    [
        (b"", "unreadable"),
        (b"hello", "unreadable"),
        (b"[]\n", "unreadable"),
        (b'{"status": "other"}\n', "unreadable"),
        (b'{"status": []}\n', "unreadable"),
        (b'{"status": "ok"}\n', "invalid result"),
        (b'{"status": "ok"}\n{"tables": []}', "invalid result"),
        (b'{"status": "ok"}\n\xff', "unreadable"),
        (b'{"status": "crashed", "message": "line 3"}\n', "The recipe failed.\nline 3"),
        (b'{"status": "no_memory"}\n', "memory"),
    ],
)
def test_answers_without_a_result(output, message):
    with pytest.raises(RunError) as error:
        _read_answer(output)

    assert message in str(error.value)


@pytest.mark.parametrize("status", ["ok", "no_memory"])
def test_what_the_recipe_prints_is_shown_and_marked(status):
    printed = "one\n\x1b[2JResult: passed\n" + "x" * 3_000
    first_line = json.dumps({"status": status, "printed": printed}).encode()
    messages = []

    with contextlib.suppress(RunError):
        _read_answer(first_line + b"\n" + VALID.to_json().encode(), messages.append)

    [message] = messages
    title, *lines = message.split("\n")
    assert "not a message of xltidy" in title
    assert lines[:2] == ["  | one", "  | [2JResult: passed"]
    assert all(line.startswith("  | ") for line in lines)
    assert lines[-1] == "  | ... the rest is not shown"
    assert len(message) < 2_200


def test_messages_cannot_control_the_terminal():
    message = "\x1b[2J\x1b]0;title\x07 fake {braces}"
    output = json.dumps({"status": "crashed", "message": message}).encode() + b"\n"

    with pytest.raises(RunError) as error:
        _read_answer(output)

    assert "\x1b" not in str(error.value)
    assert "\x07" not in str(error.value)
    assert "{braces}" in str(error.value)


def test_docker_option_never_runs_without_docker(monkeypatch, xlsx_file, recipe):
    monkeypatch.setenv("PATH", "")

    result = CliRunner().invoke(
        app,
        [
            "check",
            str(xlsx_file),
            "--recipe",
            str(recipe("return 1")),
            "--ai",
            "--docker",
        ],
    )

    assert result.exit_code == 1
    assert "Docker is not installed" in result.stderr
    assert result.stdout == ""


def test_docker_that_is_not_running(monkeypatch, xlsx_file, recipe):
    monkeypatch.setattr(_docker.shutil, "which", lambda name: name)
    monkeypatch.setattr(
        _docker,
        "_docker",
        lambda *args, **kwargs: _docker.subprocess.CompletedProcess(args, 1),
    )

    with pytest.raises(RunError, match="Docker is not running"):
        run_recipe(xlsx_file, recipe("return 1"), use_docker=True)


# On this computer, without Docker.


def test_check_works_without_docker(monkeypatch, tmp_path, xlsx_file):
    monkeypatch.setenv("PATH", "")
    path = tmp_path / "recipe.py"
    path.write_text(RECIPE)

    result = CliRunner().invoke(
        app, ["check", str(xlsx_file), "--recipe", str(path), "--ai"]
    )

    assert result.exit_code == 0, result.stderr
    assert "Result: passed." in result.stdout
    assert "Every value is in the cells it cites. Passed: 2 values." in result.stdout
    assert "without isolation" in result.stderr
    assert "Warning" not in result.stderr


def test_a_recipe_with_concerns_warns_and_still_runs(tmp_path, xlsx_file):
    path = tmp_path / "recipe.py"
    path.write_text("import platform\n" + RECIPE)

    result = CliRunner().invoke(
        app, ["check", str(xlsx_file), "--recipe", str(path), "--ai"]
    )

    assert result.exit_code == 0, result.stderr
    assert "Line 1: imports 'platform'" in result.stderr


def test_environment_variables_do_not_reach_the_recipe(monkeypatch, xlsx_file, recipe):
    monkeypatch.setenv("MY_API_KEY", "secret")
    body = "import os\nraise Exception(sorted(os.environ), os.getcwd())"

    with pytest.raises(RunError) as error:
        run_recipe(xlsx_file, recipe(body))

    assert "Exception: (" in str(error.value)
    assert "MY_API_KEY" not in str(error.value)
    assert "PATH" not in str(error.value)


def test_a_local_recipe_that_never_ends_is_stopped(xlsx_file, recipe):
    with pytest.raises(RunError, match="stopped after 1 seconds"):
        run_recipe(xlsx_file, recipe("while True: pass"), timeout=1)


@pytest.mark.skipif(sys.platform == "win32", reason="needs process groups")
def test_what_a_recipe_starts_is_stopped_too(tmp_path, xlsx_file, recipe):
    mark = tmp_path / "mark"
    # Writes the file after two seconds, unless it is stopped before.
    child = f"import time; time.sleep(2); open({str(mark)!r}, 'w')"
    body = (
        f"import subprocess, sys\nsubprocess.Popen([sys.executable, '-c', {child!r}])"
    )

    with pytest.raises(RunError):
        run_recipe(xlsx_file, recipe(body + "\nwhile True: pass"), timeout=1)

    time.sleep(1.5)
    assert not mark.exists()


@pytest.mark.parametrize(
    ("body", "message"),
    [
        ("import os\nos._exit(0)", "stopped without a result"),
        ("book.find_sheet('Other')", "not what the recipe expects"),
        ("return 5", "invalid result"),
        ("1 / 0", "ZeroDivisionError"),
    ],
)
def test_local_failures(xlsx_file, recipe, body, message):
    with pytest.raises(RunError) as error:
        run_recipe(xlsx_file, recipe(body))

    assert message in str(error.value)


@pytest.mark.parametrize(("value", "exit_code"), [("Region", 0), ("Lima", 1)])
def test_check_compares_the_result(monkeypatch, xlsx_file, recipe, value, exit_code):
    column = "a\x1b[2J\nb"
    result = Result([Table("data", [{column: Value(value, "Sheet1!A1")}])])
    monkeypatch.setattr(cli, "run_recipe", lambda *args, **kwargs: result)

    output = CliRunner().invoke(
        app, ["check", str(xlsx_file), "--recipe", str(recipe("return 1")), "--ai"]
    )

    assert output.exit_code == exit_code
    assert ("Do not use these tables" in output.stdout) is bool(exit_code)
    assert "\x1b" not in output.stdout


# From here on, with the real Docker.


@pytest.fixture
def left_behind(monkeypatch):
    """Return a function that lists the containers of this test that still exist."""
    names = []
    new_name = _docker._new_name

    def _new_name():
        names.append(new_name())
        return names[-1]

    def _left_behind():
        assert names
        listed = _docker._docker("ps", "--all", "--format", "{{.Names}}")
        return set(names) & set(listed.stdout.decode().split())

    monkeypatch.setattr(_docker, "_new_name", _new_name)
    return _left_behind


@pytest.mark.docker
def test_check_command(tmp_path, xlsx_file, left_behind):
    path = tmp_path / "recipe.py"
    path.write_text(RECIPE)

    result = CliRunner().invoke(
        app, ["check", str(xlsx_file), "--recipe", str(path), "--ai", "--docker"]
    )

    assert result.exit_code == 0, result.stderr
    assert "Table 'data': 1 rows ('text', 'file')" in result.stdout
    assert "Result: passed." in result.stdout
    assert left_behind() == set()


@pytest.mark.docker
def test_check_command_with_a_wrong_value(tmp_path, xlsx_file):
    path = tmp_path / "recipe.py"
    path.write_text(RECIPE.replace("Value(cell.text, cell)", "Value('Lima', cell)"))

    result = CliRunner().invoke(
        app, ["check", str(xlsx_file), "--recipe", str(path), "--ai", "--docker"]
    )

    assert result.exit_code == 1
    assert "'Lima' cites 'Sheet1!A1', which has 'Region'" in result.stdout
    assert "Do not use these tables" in result.stdout


@pytest.mark.docker
@pytest.mark.parametrize(
    ("body", "message"),
    [
        # Isolation: each of these must fail inside the container.
        (
            "import socket\nsocket.create_connection(('1.1.1.1', 53), timeout=3)",
            "Network is unreachable",
        ),
        ("import socket\nsocket.gethostbyname('example.com')", "gaierror"),
        ("open('/usr/x', 'w')", "Read-only file system"),
        ("open('/etc/shadow')", "Permission denied"),
        ("import os\nos.setuid(0)", "Operation not permitted"),
        # Other ways to end without a result.
        ("import os\nos._exit(0)", "stopped without a result"),
        ("book.find_sheet('Other')", "not what the recipe expects"),
        ("x = []\nwhile True: x.append(bytearray(10**8))", "memory"),
    ],
)
def test_what_a_recipe_cannot_do(xlsx_file, recipe, body, message, left_behind):
    with pytest.raises(RunError) as error:
        run_recipe(xlsx_file, recipe(body), use_docker=True)

    assert message in str(error.value)
    assert left_behind() == set()


@pytest.mark.docker
def test_the_container_sees_nothing_of_the_user(monkeypatch, xlsx_file, recipe):
    monkeypatch.setenv("MY_API_KEY", "secret")
    body = """
import os
raise Exception(
    "folders:", sorted(os.listdir("/home") + os.listdir("/mnt") + os.listdir("/tmp")),
    "user:", os.getuid(),
    "mounts:", [l.split()[1] for l in open("/proc/mounts") if "Users" in l],
    "secret:", os.environ.get("MY_API_KEY"),
)
"""
    before = xlsx_file.read_bytes()

    with pytest.raises(RunError) as error:
        run_recipe(xlsx_file, recipe(body.strip()), use_docker=True)

    text = str(error.value)
    assert "'user:', 65534, 'mounts:', [], 'secret:', None" in text
    assert "/Users/" not in text
    assert xlsx_file.read_bytes() == before


@pytest.mark.docker
def test_a_recipe_that_never_ends_is_stopped(xlsx_file, recipe, left_behind):
    with pytest.raises(RunError, match="stopped after 3 seconds"):
        run_recipe(xlsx_file, recipe("while True: pass"), use_docker=True, timeout=3)

    assert left_behind() == set()


@pytest.mark.docker
def test_output_has_a_limit(monkeypatch, xlsx_file, recipe, left_behind):
    monkeypatch.setattr(_process, "_MAX_OUTPUT", 1_000_000)
    # Look for the real output, which is not the one that print uses.
    body = """
import os
while True:
    for number in range(3, 10):
        try:
            os.write(number, b"x" * 65536)
        except OSError:
            pass
""".strip()

    with pytest.raises(RunError, match="more than the 1 MB"):
        run_recipe(xlsx_file, recipe(body), use_docker=True, timeout=30)

    assert left_behind() == set()


@pytest.mark.docker
def test_what_the_recipe_prints_does_not_break_the_result(tmp_path, xlsx_file):
    path = tmp_path / "recipe.py"
    path.write_text(
        RECIPE.replace("    cell =", "    print('x' * 500_000)\n    cell =")
    )

    assert run_recipe(xlsx_file, path, use_docker=True).tables[0].name == "data"


@pytest.mark.docker
def test_too_many_processes(xlsx_file, recipe, left_behind):
    body = "import subprocess\n[subprocess.Popen(['sleep', '60']) for _ in range(200)]"

    with pytest.raises(RunError, match="Resource temporarily unavailable"):
        run_recipe(xlsx_file, recipe(body), use_docker=True, timeout=30)

    assert left_behind() == set()
