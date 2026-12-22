"""Point out what a recipe does that recipes do not usually need.

This only informs. It is not a security barrier: Python has many ways to hide what a
program does, and whoever tries can avoid every rule here.
"""

import ast

from xltidy.report import quote

_USUAL_MODULES = frozenset(
    "__future__ calendar collections collections.abc dataclasses datetime decimal enum "
    "fractions functools itertools math operator re statistics string typing "
    "unicodedata xltidy.recipe".split()
)
_UNUSUAL_NAMES = frozenset(
    "__builtins__ __import__ __loader__ __spec__ breakpoint compile delattr eval exec "
    "globals input locals open setattr vars".split()
)
_MAX_CONCERNS = 10


def review_recipe(code: bytes) -> list[str]:
    """Return one line for each concern, with where it is."""
    try:
        tree = ast.parse(code)
    except SyntaxError:
        return []  # It cannot run either, and that error is clearer.
    except (ValueError, RecursionError, MemoryError):
        return ["It could not be reviewed."]
    # Without repeating the same concern in the same line.
    found = dict.fromkeys(
        (node.lineno, concern)
        for node in ast.walk(tree)
        for concern in _find_concerns(node)
    )
    lines = [f"Line {line}: {concern}" for line, concern in sorted(found)]
    if len(lines) > _MAX_CONCERNS:
        rest = len(lines) - _MAX_CONCERNS
        lines[_MAX_CONCERNS:] = [f"... and {rest:,} more"]
    return lines


def _find_concerns(node: ast.AST) -> list[str]:
    match node:
        case ast.Import(names=names):
            modules = [alias.name for alias in names]
        case ast.ImportFrom(module=module, level=level):
            modules = ["." * level + (module or "")]
        case ast.Name(id=name) if name in _UNUSUAL_NAMES:
            return [f"uses {name}"]
        case ast.Attribute(attr=name) if name.startswith("__"):
            return [f"uses {quote(name)}, an internal part of Python"]
        case ast.Call(func=ast.Name(id="getattr"), args=[_, name, *_]) if not (
            isinstance(name, ast.Constant) and not str(name.value).startswith("_")
        ):
            return ["uses getattr with a name that is hidden or internal"]
        case _:
            return []
    return [f"imports {quote(m)}" for m in modules if m not in _USUAL_MODULES]
