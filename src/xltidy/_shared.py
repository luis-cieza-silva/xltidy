"""Rules that every reader follows, so all formats give the same result."""

_MAX_EXAMPLES = 5


def simplify_number(number: int | float) -> int | float:
    """Return 1 instead of 1.0, because each format stores whole numbers its way."""
    is_whole = isinstance(number, float) and number.is_integer()
    return int(number) if is_whole and abs(number) < 2**53 else number


def list_examples(coordinates: list[str]) -> str:
    shown = ", ".join(coordinates[:_MAX_EXAMPLES])
    return f"{shown}, ..." if len(coordinates) > _MAX_EXAMPLES else shown


def impossible_dates_warning(sheet_name: str, coordinates: list[str]) -> str:
    return (
        f"Sheet {sheet_name!r}: {len(coordinates)} cells have a date format but "
        f"are not possible dates ({list_examples(coordinates)}). "
        "They are read as numbers."
    )
