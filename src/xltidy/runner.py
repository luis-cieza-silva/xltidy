"""Run a recipe, on this computer or in Docker, and return its result."""

import json
from collections.abc import Callable
from pathlib import Path

from xltidy._docker import run_in_docker
from xltidy._local import run_locally
from xltidy._process import RunError, clean
from xltidy._program import pack_request
from xltidy.result import InvalidResultError, Result
from xltidy.review import review_recipe

__all__ = ["RunError", "run_recipe"]

TIMEOUT = 120

_FAILURES = {
    "unreadable": "{message}",
    "unexpected_file": "The file is not what the recipe expects. {message}",
    "invalid_result": "The recipe returned an invalid result. {message}",
    "crashed": "The recipe failed.\n{message}",
    "no_memory": "The recipe needed more memory than it can use.",
}


def run_recipe(
    workbook: Path,
    recipe: Path,
    *,
    use_docker: bool = False,
    timeout: float = TIMEOUT,
    notify: Callable[[str], None] = lambda message: None,
) -> Result:
    """Run the recipe on the workbook and return its result, already validated.

    `notify` receives what the user must know before the recipe runs.
    """
    code = recipe.read_bytes()
    request = pack_request(workbook.name, code, workbook.read_bytes())
    if concerns := review_recipe(code):
        notify(
            "Warning: this recipe does something that recipes do not usually need. "
            "Review it before trusting it.\n" + "\n".join(f"  {c}" for c in concerns)
        )
    if use_docker:
        output, errors = run_in_docker(request, timeout, notify)
    else:
        notify("The recipe runs on this computer without isolation (see --docker).")
        output, errors = run_locally(request, timeout)
    if not output:
        raise RunError(f"The recipe stopped without a result.\n{errors}")
    return _read_answer(output)


def _read_answer(output: bytes) -> Result:
    """Turn the output of the recipe into a result. The output is not trusted."""
    first_line, _, content = output.partition(b"\n")
    try:
        outcome = json.loads(first_line)
        status, message = outcome["status"], str(outcome.get("message", ""))
        if status != "ok":
            raise RunError(_FAILURES[status].format(message=clean(message)).strip())
        return Result.from_json(content.decode())
    except InvalidResultError as error:
        message = _FAILURES["invalid_result"].format(message=clean(str(error)))
        raise RunError(message) from error
    except (ValueError, KeyError, TypeError, AttributeError, RecursionError) as error:
        raise RunError("The recipe returned something unreadable.") from error
