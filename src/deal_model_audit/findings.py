"""Finding model shared by all checks."""
from __future__ import annotations

from dataclasses import dataclass, asdict

SEVERITIES = ("critical", "high", "medium", "low", "info")
SEVERITY_RANK = {s: i for i, s in enumerate(SEVERITIES)}


@dataclass
class Finding:
    check: str
    severity: str
    sheet: str
    cell: str
    message: str
    detail: str = ""

    @property
    def location(self) -> str:
        return f"{self.sheet}!{self.cell}" if self.cell else self.sheet

    def to_dict(self) -> dict:
        d = asdict(self)
        d["location"] = self.location
        return d


def sort_findings(findings: list[Finding]) -> list[Finding]:
    from openpyxl.utils.cell import coordinate_to_tuple

    def key(f: Finding):
        try:
            r, c = coordinate_to_tuple(f.cell.split(":")[0]) if f.cell else (0, 0)
        except Exception:
            r, c = (0, 0)
        return (SEVERITY_RANK.get(f.severity, 9), f.sheet.lower(), r, c, f.check)

    return sorted(findings, key=key)
