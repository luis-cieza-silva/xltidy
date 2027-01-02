import sys
import time

import pytest

from driftmend import _process
from driftmend._local import run_locally
from driftmend._process import RunError


def test_it_gets_the_request_and_returns_the_output():
    program = "print(sys.stdin.read()[::-1]); print('note', file=sys.stderr)"

    output, errors = run_locally(program, b"abc", 20)

    assert output.split() == [b"cba"]
    assert errors == "note"


def test_the_environment_and_the_folder_of_the_user_do_not_reach_it(monkeypatch):
    monkeypatch.setenv("MY_API_KEY", "secret")
    folder = _process.__file__.rpartition("/src/")[0]

    program = "import os; print(sorted(os.environ), os.getcwd())"

    output, _ = run_locally(program, b"", 20)

    text = output.decode()
    assert "MY_API_KEY" not in text and "'PATH'" not in text
    assert folder not in text


def test_a_program_that_never_ends_is_stopped():
    with pytest.raises(RunError, match="stopped after 1 seconds"):
        run_locally("while True: pass", b"", 1)


@pytest.mark.skipif(sys.platform == "win32", reason="needs process groups")
def test_what_it_starts_is_stopped_too(tmp_path):
    mark = tmp_path / "mark"
    child = f"import time; time.sleep(2); open({str(mark)!r}, 'w')"
    program = f"import subprocess\nsubprocess.Popen([sys.executable, '-c', {child!r}])"

    with pytest.raises(RunError):
        run_locally(program + "\nwhile True: pass", b"", 1)

    time.sleep(1.5)
    assert not mark.exists()


def test_the_output_has_a_limit(monkeypatch):
    monkeypatch.setattr(_process, "_MAX_OUTPUT", 1_000_000)

    with pytest.raises(RunError, match="more than the 1 MB"):
        run_locally("while True: print('x' * 65536)", b"", 20)


def test_errors_cannot_control_the_terminal():
    _, errors = run_locally(r"sys.stderr.write('\x1b[2Jfake')", b"", 20)

    assert errors == "[2Jfake"
