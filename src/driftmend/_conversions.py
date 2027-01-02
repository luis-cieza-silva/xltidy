"""Tell whether a cell has nothing, or only a mark that a figure does not exist."""

import unicodedata
from functools import lru_cache

from driftmend.book import CellValue

_MARKS = frozenset(
    "- -- --- – — . .. ... … * n.d. n.d nd n/d n.a. n.a na n/a".split()
    + "s.d. s/d s.i. s/i".split()
)


def is_blank(content: CellValue) -> bool:
    return content is None or (isinstance(content, str) and not content.strip())


def is_mark(content: CellValue) -> bool:
    return isinstance(content, str) and _clean(content).casefold() in _MARKS


@lru_cache(maxsize=50_000)
def _clean(text: str) -> str:
    return " ".join(unicodedata.normalize("NFC", text).split())
