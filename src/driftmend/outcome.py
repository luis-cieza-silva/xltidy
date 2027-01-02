"""What happened in a run."""

from dataclasses import dataclass, field
from enum import StrEnum

from driftmend.check import Check, Finding, Guess, Kind, ScriptError, Verdict


class Outcome(StrEnum):
    FIRST = "first table"
    DELIVERED = "delivered"
    WITH_DOUBTS = "delivered with doubts"
    STOPPED = "stopped"
    ACCEPTED = "accepted"
    REPAIRED = "repaired"
    UNDONE = "repair undone"


@dataclass(frozen=True, slots=True)
class BrokenExample:
    form: int
    file: str
    error: ScriptError | None = None
    difference: str = ""


@dataclass(frozen=True, slots=True)
class LastDelivery:
    file: str
    when: str
    stops: int


@dataclass(slots=True)
class Run:
    number: int
    outcome: Outcome
    file: str
    # Empty if no file is written.
    out: str
    compared_with: str = ""
    check: Check | None = None
    broken: list[BrokenExample] = field(default_factory=list)
    # File and reason.
    left_out: list[tuple[str, str]] = field(default_factory=list)
    # How many earlier files were read well.
    earlier: int = 0
    rows: int | None = None
    is_new_form: bool = False
    is_new_table: bool = False
    table_hash: str = ""
    left_out_index: tuple[int, ...] = ()
    # The newest earlier file.
    first_earlier: str = ""
    folder: str = ""
    has_table: bool = False
    last_delivery: LastDelivery | None = None
    changed: list[str] = field(default_factory=list)
    repair_problem: str = ""
    guesses: list[Guess] = field(default_factory=list)
    seconds: float = 0
    when: str = ""
    script_hash: str = ""

    @property
    def can_be_repaired(self) -> bool:
        return bool(self.check and self.check.is_clear and not self.broken)

    @property
    def is_delivered(self) -> bool:
        return self.outcome is not Outcome.STOPPED


def read_record(record: dict) -> Run | None:
    try:
        data = {key: value for key, value in record.items() if key != "text"}
        if check := data.get("check"):
            findings = [
                Finding(**{**f, "kind": Kind(f["kind"]), "lines": tuple(f["lines"])})
                for f in check["findings"]
            ]
            data["check"] = Check(
                **{
                    **check,
                    "verdict": Verdict(check["verdict"]),
                    "findings": findings,
                    "error": _read_error(check["error"]),
                }
            )
        data["broken"] = [
            BrokenExample(**{**b, "error": _read_error(b["error"])})
            for b in data["broken"]
        ]
        if last := data.get("last_delivery"):
            data["last_delivery"] = LastDelivery(**last)
        data["left_out"] = [tuple(item) for item in data["left_out"]]
        data["left_out_index"] = tuple(data["left_out_index"])
        data["guesses"] = [Guess(**guess) for guess in data["guesses"]]
        return Run(**{**data, "outcome": Outcome(data["outcome"])})
    except (KeyError, TypeError, ValueError):
        return None


def _read_error(data: dict | None) -> ScriptError | None:
    return ScriptError(**data) if data else None
