"""What the checks found, grouped so that many equal problems stay readable."""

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
    """One kind of problem, how many times it happened and a few examples."""

    count: int = 0
    examples: list[str] = field(default_factory=list)


@dataclass(slots=True)
class Report:
    failures: dict[str, Finding] = field(default_factory=dict)
    warnings: dict[str, Finding] = field(default_factory=dict)
    # The name of each check and how it ended, such as "Passed: 385 values".
    checks: dict[str, str] = field(default_factory=dict)

    @property
    def passed(self) -> bool:
        return not self.failures

    def fail(self, message: str, example: str = "") -> None:
        _add(self.failures, message, example)

    def warn(self, message: str, example: str = "") -> None:
        _add(self.warnings, message, example)

    def add(self, other: "Report") -> None:
        """Add what another check found. Each check has its own messages."""
        self.failures |= other.failures
        self.warnings |= other.warnings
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


def _add(findings: dict[str, Finding], message: str, example: str) -> None:
    finding = findings.setdefault(message, Finding())
    finding.count += 1
    if example and len(finding.examples) < _MAX_EXAMPLES:
        finding.examples.append(example)
