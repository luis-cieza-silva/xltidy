"""What the checks found, grouped so that many equal problems stay readable."""

from bisect import bisect_right
from dataclasses import dataclass, field

_MAX_EXAMPLES = 5
_MAX_TEXT = 80


def quote(value: object, limit: int = _MAX_TEXT) -> str:
    """Return a value as one safe line.

    Names, values and cells come from untrusted files and recipes. `repr` escapes line
    breaks and control characters, so they cannot forge lines or alter the terminal.
    """
    if isinstance(value, str) and len(value) > limit:
        return repr(value[:limit]) + "..."
    return repr(value) if isinstance(value, str) else str(value)


@dataclass(slots=True)
class Finding:
    """One kind of problem, how many times it happened and the worst examples."""

    count: int = 0
    # The examples with more weight go first, and the rest keep their order.
    examples: list[str] = field(default_factory=list)
    # The tables may have wrong figures or labels, although no check failed.
    is_doubtful: bool = False
    _weights: list[float] = field(default_factory=list)

    def add(self, example: str, weight: float) -> None:
        self.count += 1
        if not example:
            return
        place = bisect_right(self._weights, -weight)
        if place < _MAX_EXAMPLES:
            self._weights.insert(place, -weight)
            self.examples.insert(place, example)
            del self._weights[_MAX_EXAMPLES:], self.examples[_MAX_EXAMPLES:]


@dataclass(slots=True)
class Report:
    failures: dict[str, Finding] = field(default_factory=dict)
    warnings: dict[str, Finding] = field(default_factory=dict)
    # The name of each check and how it ended, such as "Passed: 385 values".
    checks: dict[str, str] = field(default_factory=dict)

    @property
    def passed(self) -> bool:
        return not self.failures

    @property
    def has_doubts(self) -> bool:
        """Tell whether some figures or labels may be wrong, if no check failed."""
        return any(finding.is_doubtful for finding in self.warnings.values())

    def fail(self, message: str, example: str = "", *, weight: float = 0) -> None:
        self.failures.setdefault(message, Finding()).add(example, weight)

    def warn(
        self,
        message: str,
        example: str = "",
        *,
        weight: float = 0,
        is_doubtful: bool = False,
    ) -> None:
        finding = self.warnings.setdefault(message, Finding())
        finding.add(example, weight)
        finding.is_doubtful |= is_doubtful

    def add(self, other: "Report") -> None:
        """Add what another check found. Each check has its own messages."""
        self.failures |= other.failures
        # The warnings about figures that may be wrong go first.
        warnings = (self.warnings | other.warnings).items()
        self.warnings = dict(sorted(warnings, key=lambda item: not item[1].is_doubtful))
        self.checks |= other.checks

    def render(self) -> str:
        lines = []
        for label, findings in (("Failed", self.failures), ("Warning", self.warnings)):
            for message, finding in findings.items():
                count = f" ({finding.count:,})" if finding.examples else ""
                lines.append(f"{label}: {message}{count}")
                lines += [f"  {example}" for example in finding.examples]
                if finding.examples and finding.count > len(finding.examples):
                    lines.append(
                        f"  ... {finding.count - len(finding.examples):,} more"
                    )
        return "\n".join(lines)
