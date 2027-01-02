"""What a command says to a person, before it is drawn in the terminal."""

from collections.abc import Sequence
from dataclasses import dataclass


@dataclass(frozen=True, slots=True)
class Row:
    label: str
    text: str


@dataclass(frozen=True, slots=True)
class Note:
    title: str
    example: str = ""
    where: str = ""
    why: str = ""
    to_do: str = ""
    is_minor: bool = False
    sheets: tuple[str, ...] = ()
    which: tuple[str, ...] = ()


@dataclass(frozen=True, slots=True)
class Part:
    title: str = ""
    lines: tuple[str | Row, ...] = ()
    notes: tuple[Note, ...] = ()
    style: str = "bold"


@dataclass(frozen=True, slots=True)
class Page:
    answer: str
    style: str
    lines: tuple[str | Row, ...] = ()
    parts: tuple[Part, ...] = ()


def count(number: int, noun: str) -> str:
    return f"{number:,} {noun}{'' if number == 1 else 's'}"


def join_words(words: Sequence[str]) -> str:
    return " and ".join(filter(None, [", ".join(words[:-1]), *words[-1:]]))
