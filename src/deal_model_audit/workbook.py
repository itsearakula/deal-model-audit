"""Workbook loading and a light view over cells."""
from __future__ import annotations

import re
from dataclasses import dataclass, field
from typing import Any

import openpyxl
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.formula import ArrayFormula

from .formulas import ERROR_CODES


def addr(row: int, col: int) -> str:
    return f"{get_column_letter(col)}{row}"


def formula_text(value: Any) -> str | None:
    if isinstance(value, ArrayFormula):
        return value.text
    if isinstance(value, str) and value.startswith("="):
        return value
    return None


@dataclass
class Cell:
    sheet: str
    row: int
    col: int
    value: Any  # formula string or constant
    cached: Any = None
    font_rgb: str | None = None

    @property
    def address(self) -> str:
        return addr(self.row, self.col)

    @property
    def formula(self) -> str | None:
        return formula_text(self.value)

    @property
    def is_formula(self) -> bool:
        return self.formula is not None

    @property
    def is_number(self) -> bool:
        return isinstance(self.value, (int, float)) and not isinstance(self.value, bool)

    @property
    def is_text(self) -> bool:
        return isinstance(self.value, str) and not self.value.startswith("=")

    @property
    def error(self) -> str | None:
        for v in (self.value, self.cached):
            if isinstance(v, str) and v.strip().upper() in ERROR_CODES:
                return v.strip().upper()
        return None


@dataclass
class Sheet:
    name: str
    state: str
    cells: dict[tuple[int, int], Cell] = field(default_factory=dict)
    hidden_rows: list[int] = field(default_factory=list)
    hidden_cols: list[str] = field(default_factory=list)
    max_row: int = 0
    max_col: int = 0

    def get(self, row: int, col: int) -> Cell | None:
        return self.cells.get((row, col))

    def label_for_row(self, row: int) -> str | None:
        """Left-most text cell in the row (the line-item label)."""
        best = None
        for (r, c), cell in self.cells.items():
            if r == row and cell.is_text and cell.value.strip():
                if best is None or c < best[0]:
                    best = (c, cell.value.strip())
        return best[1] if best else None

    def rows(self) -> dict[int, list[Cell]]:
        out: dict[int, list[Cell]] = {}
        for (r, c), cell in self.cells.items():
            out.setdefault(r, []).append(cell)
        for r in out:
            out[r].sort(key=lambda x: x.col)
        return out

    def cols(self) -> dict[int, list[Cell]]:
        out: dict[int, list[Cell]] = {}
        for (r, c), cell in self.cells.items():
            out.setdefault(c, []).append(cell)
        for c in out:
            out[c].sort(key=lambda x: x.row)
        return out


@dataclass
class Workbook:
    path: str
    sheets: list[Sheet]
    external_links: list[str] = field(default_factory=list)
    defined_names: list[str] = field(default_factory=list)
    defined_name_refs: list[tuple[str, str, str | None]] = field(default_factory=list)  # (name, refers_to, scope sheet or None)
    has_cached_values: bool = False

    @property
    def sheet_names(self) -> list[str]:
        return [s.name for s in self.sheets]

    def sheet(self, name: str) -> Sheet | None:
        for s in self.sheets:
            if s.name.lower() == name.lower():
                return s
        return None

    def all_cells(self):
        for s in self.sheets:
            yield from s.cells.values()


def load_workbook(path: str) -> Workbook:
    wb = openpyxl.load_workbook(path, data_only=False)
    try:
        wbv = openpyxl.load_workbook(path, data_only=True)
    except Exception:  # pragma: no cover - defensive
        wbv = None
    sheets: list[Sheet] = []
    cached_found = False
    for ws in wb.worksheets:
        sh = Sheet(name=ws.title, state=ws.sheet_state)
        wsv = wbv[ws.title] if wbv is not None and ws.title in wbv.sheetnames else None
        for row in ws.iter_rows():
            for c in row:
                if c.value is None:
                    continue
                cached = None
                if wsv is not None:
                    cached = wsv.cell(row=c.row, column=c.column).value
                    if formula_text(c.value) is not None and cached is not None:
                        cached_found = True
                val = c.value
                if isinstance(val, ArrayFormula):
                    val = val  # keep; formula_text handles it
                cell = Cell(ws.title, c.row, c.column, val, cached)
                try:
                    fc = c.font.color if c.font is not None else None
                    if fc is not None and fc.type == "rgb" and isinstance(fc.rgb, str):
                        cell.font_rgb = fc.rgb.upper()
                except Exception:  # pragma: no cover - odd style records
                    pass
                sh.cells[(c.row, c.column)] = cell
                sh.max_row = max(sh.max_row, c.row)
                sh.max_col = max(sh.max_col, c.column)
        for r, dim in ws.row_dimensions.items():
            if dim.hidden:
                sh.hidden_rows.append(r)
        for key, dim in ws.column_dimensions.items():
            if dim.hidden:
                lo = dim.min or openpyxl.utils.column_index_from_string(key)
                hi = dim.max or lo
                for ci in range(lo, hi + 1):
                    sh.hidden_cols.append(get_column_letter(ci))
        sh.hidden_rows.sort()
        sheets.append(sh)
    links: list[str] = []
    for link in getattr(wb, "_external_links", []) or []:
        try:
            target = link.file_link.Target
        except Exception:  # pragma: no cover
            target = str(link)
        links.append(str(target))
    names: list[str] = []
    refs: list[tuple[str, str, str | None]] = []
    try:
        names = list(wb.defined_names.keys())
        for n in names:
            dn = wb.defined_names[n]
            refs.append((n, str(dn.attr_text or ""), None))
    except Exception:  # pragma: no cover
        pass
    for ws in wb.worksheets:
        try:
            for n in ws.defined_names.keys():
                refs.append((n, str(ws.defined_names[n].attr_text or ""), ws.title))
        except Exception:  # pragma: no cover
            pass
    return Workbook(path=path, sheets=sheets, external_links=links, defined_names=names, defined_name_refs=refs, has_cached_values=cached_found)
