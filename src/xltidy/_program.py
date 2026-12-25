"""Run a recipe. This is the program that starts in another process or container.

It receives the recipe and the workbook through standard input and answers through
standard output, so a container needs no access to any folder of the user.
"""

import importlib.util
import io
import json
import os
import struct
import sys
import tempfile
import traceback
from collections.abc import Callable
from contextlib import redirect_stdout
from pathlib import Path
from typing import BinaryIO

from xltidy.book import ReadError
from xltidy.read import read_book
from xltidy.recipe import InvalidResultError, RecipeBook, RecipeError, Result

# The size of the name, the recipe and the workbook.
HEADER = struct.Struct(">IIQ")
_MAX_MESSAGE = 4_000
_MARKDOWN = (
    "That line is Markdown and not Python. Remove it: recipe.py must have only code."
)
# The host shows less. This only keeps a recipe from filling the memory.
_MAX_PRINTED = 20_000


class _Printed(io.TextIOBase):
    """Keep the start of what the recipe prints."""

    def __init__(self):
        self.text = ""

    def writable(self) -> bool:
        return True

    def write(self, text: str) -> int:
        self.text += text[: max(0, _MAX_PRINTED - len(self.text))]
        return len(text)


def pack_request(name: str, recipe: bytes, workbook: bytes) -> bytes:
    encoded = name.encode()
    header = HEADER.pack(len(encoded), len(recipe), len(workbook))
    return header + encoded + recipe + workbook


def _unpack_request(stream: BinaryIO) -> tuple[str, bytes, bytes]:
    name, recipe, workbook = HEADER.unpack(stream.read(HEADER.size))
    return stream.read(name).decode(), stream.read(recipe), stream.read(workbook)


def answer(name: str, recipe: bytes, workbook: bytes, folder: Path) -> bytes:
    """Run the recipe and return a line with the outcome, then the result."""
    printed = _Printed()
    outcome, result = _try(name, recipe, workbook, folder, printed)
    if printed.text.strip():
        outcome["printed"] = printed.text
    return json.dumps(outcome).encode() + b"\n" + result.encode()


def _try(
    name: str, recipe: bytes, workbook: bytes, folder: Path, printed: _Printed
) -> tuple[dict[str, str], str]:
    try:
        return {"status": "ok"}, _run(name, recipe, workbook, folder, printed)
    except ReadError as error:
        status, message = "unreadable", str(error)
    except RecipeError as error:
        status, message = "unexpected_file", str(error)
    except InvalidResultError as error:
        status, message = "invalid_result", f"{error}{_locate(error, folder)}"
    except MemoryError:
        status, message = "no_memory", ""
    except BaseException as error:  # Also SystemExit, if the recipe calls exit().
        status, message = "crashed", _describe(error, folder)
    return {"status": status, "message": message[-_MAX_MESSAGE:]}, ""


def _run(
    name: str, recipe: bytes, workbook: bytes, folder: Path, printed: _Printed
) -> str:
    # The name can be anything, so it is not used as a path. The extension says
    # nothing here either: the user already saw that warning in `inspect`.
    workbook_path = folder / "workbook"
    workbook_path.write_bytes(workbook)
    try:
        book = read_book(workbook_path)
    except ReadError as error:
        raise ReadError(str(error).replace(workbook_path.name, name, 1)) from error
    book.name = name

    with redirect_stdout(printed):
        transform = _load(recipe, folder)
        result = transform(RecipeBook(book))
    if not isinstance(result, Result):
        raise InvalidResultError(
            f"transform() returned {type(result).__name__} instead of a Result."
        )
    return result.to_json()


def _load(recipe: bytes, folder: Path) -> Callable:
    # Saved as a file so that errors show the line of the recipe.
    path = folder / "recipe.py"
    path.write_bytes(recipe)
    spec = importlib.util.spec_from_file_location("recipe", path)
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    transform = getattr(module, "transform", None)
    if not callable(transform):
        raise InvalidResultError("The recipe has no function named transform.")
    return transform


def _describe(error: BaseException, folder: Path) -> str:
    """Return the traceback from the first line of the recipe."""
    details = traceback.TracebackException.from_exception(error)
    path = str(folder / "recipe.py")
    frames = list(details.stack)
    first = next((n for n, f in enumerate(frames) if f.filename == path), len(frames))
    details.stack = traceback.StackSummary.from_list(frames[first:])
    text = "".join(details.format(chain=False)).replace(path, "recipe.py").strip()
    if isinstance(error, SyntaxError) and (error.text or "").strip().startswith("```"):
        text += f"\n{_MARKDOWN}"
    return text


def _locate(error: BaseException, folder: Path) -> str:
    """Return the lines of the recipe that led to the error, the last one first."""
    path = str(folder / "recipe.py")
    frames = [
        f for f in traceback.extract_tb(error.__traceback__) if f.filename == path
    ]
    return "".join(
        f"\n  {'called from line' if number else 'recipe.py, line'} {frame.lineno}: "
        f"{frame.line}"
        for number, frame in enumerate(reversed(frames[-3:]))
    )


def main() -> None:
    # Keep the real output, and send anything else that writes there to standard error.
    output = os.fdopen(os.dup(1), "wb")
    os.dup2(2, 1)
    request = _unpack_request(sys.stdin.buffer)
    with tempfile.TemporaryDirectory() as folder:
        output.write(answer(*request, Path(folder)))
    output.flush()


if __name__ == "__main__":
    main()
