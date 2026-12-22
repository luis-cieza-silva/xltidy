import re
from pathlib import Path

import pytest

from xltidy.review import review_recipe


def test_the_recipe_in_the_readme_has_no_concerns():
    readme = Path(__file__).parent.parent / "README.md"
    [code] = re.findall(r"```python\n(.*?)```", readme.read_text("utf-8"), re.DOTALL)

    assert review_recipe(code.encode()) == []


@pytest.mark.parametrize(
    "code",
    [
        "import re, math\nfrom collections.abc import Iterable",
        "from xltidy.recipe import Result\nx = getattr(cell, 'value', None)",
        "class A:\n    def __init__(self): self._x = 1",
        "x = 'import os; open(1)'  # eval",
        "def transform(book:",
    ],
)
def test_usual_code(code):
    assert review_recipe(code.encode()) == []


@pytest.mark.parametrize(
    ("code", "concern"),
    [
        ("import os", "Line 1: imports 'os'"),
        ("x = 1\nimport os.path as re", "Line 2: imports 'os.path'"),
        ("from urllib import request", "Line 1: imports 'urllib'"),
        ("from . import other", "Line 1: imports '.'"),
        ("from xltidy import cli", "Line 1: imports 'xltidy'"),
        ("def f():\n    import socket", "Line 2: imports 'socket'"),
        ("open('x')", "Line 1: uses open"),
        ("read = open", "Line 1: uses open"),
        ("eval('1')", "Line 1: uses eval"),
        ("__import__('os')", "Line 1: uses __import__"),
        ("().__class__", "Line 1: uses '__class__', an internal part of Python"),
        ("getattr(x, '__class__')", "Line 1: uses getattr with a name"),
        ("getattr(x, name)", "Line 1: uses getattr with a name"),
    ],
)
def test_concerns(code, concern):
    [found] = review_recipe(code.encode())

    assert found.startswith(concern)


def test_many_concerns_are_cut():
    code = "\n".join(f"import module{n}" for n in range(50))

    concerns = review_recipe(code.encode())

    assert len(concerns) == 11
    assert concerns[-1] == "... and 40 more"


@pytest.mark.parametrize("code", [b"\0", b"x = " + b"(" * 5000, b"-" * 200_000 + b"1"])
def test_code_that_cannot_be_reviewed_does_not_break(code):
    assert review_recipe(code) in ([], ["It could not be reviewed."])
