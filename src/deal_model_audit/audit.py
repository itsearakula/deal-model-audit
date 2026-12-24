"""High-level Python API."""
from __future__ import annotations

from collections import Counter
from dataclasses import dataclass, field

from .checks import ALL_CHECKS
from .findings import SEVERITIES, Finding, sort_findings
from .workbook import Workbook, load_workbook


@dataclass
class AuditResult:
    path: str
    findings: list[Finding]
    sheets: list[str] = field(default_factory=list)
    formula_cells: int = 0
    cells: int = 0

    @property
    def counts(self) -> dict[str, int]:
        c = Counter(f.severity for f in self.findings)
        return {s: c.get(s, 0) for s in SEVERITIES}

    def to_dict(self) -> dict:
        return {
            "file": self.path,
            "sheets": self.sheets,
            "cells": self.cells,
            "formula_cells": self.formula_cells,
            "counts": self.counts,
            "findings": [f.to_dict() for f in self.findings],
        }


def run_checks(wb: Workbook, disable: set[str] | None = None) -> list[Finding]:
    disable = disable or set()
    findings: list[Finding] = []
    for fn in ALL_CHECKS:
        for f in fn(wb):
            if f.check not in disable:
                findings.append(f)
    return sort_findings(findings)


def audit(path: str, disable: set[str] | None = None) -> AuditResult:
    wb = load_workbook(path)
    findings = run_checks(wb, disable)
    cells = list(wb.all_cells())
    return AuditResult(
        path=path,
        findings=findings,
        sheets=wb.sheet_names,
        formula_cells=sum(1 for c in cells if c.is_formula),
        cells=len(cells),
    )
