import os
import sys

import pytest
from openpyxl import Workbook

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
sys.path.insert(0, os.path.join(ROOT, "src"))
EXAMPLES = os.path.join(ROOT, "examples")


def make_wb(tmp_path, sheets: dict, name="m.xlsx", hidden=None, hidden_rows=None, hidden_cols=None):
    """sheets: {sheet_name: {cell: value}}. """
    wb = Workbook()
    first = True
    for sname, cells in sheets.items():
        ws = wb.active if first else wb.create_sheet(sname)
        ws.title = sname
        first = False
        for addr, v in cells.items():
            ws[addr] = v
        for r in (hidden_rows or {}).get(sname, []):
            ws.row_dimensions[r].hidden = True
        for c in (hidden_cols or {}).get(sname, []):
            ws.column_dimensions[c].hidden = True
        if hidden and sname in hidden:
            ws.sheet_state = hidden[sname]
    p = tmp_path / name
    wb.save(p)
    return str(p)


def checks_at(result, check):
    return sorted(f.location for f in result.findings if f.check == check)
