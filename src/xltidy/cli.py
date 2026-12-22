"""The `xltidy` command."""

import typer

app = typer.Typer(no_args_is_help=True)


@app.callback()
def main() -> None:
    """Turn hard-to-read Excel files into tidy tables."""
