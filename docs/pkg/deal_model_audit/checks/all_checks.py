"""Deterministic checks. Each takes a Workbook and returns findings."""
from __future__ import annotations

import re
from collections import Counter

from openpyxl.utils import get_column_letter

from ..findings import Finding
from ..formulas import (
    errors_in_formula,
    find_refs,
    normalize_formula,
    numeric_literals,
)
from ..workbook import Cell, Sheet, Workbook, addr

CHECK_INFO = {
    "broken_formula": "Formulas containing #REF!, or cells showing #DIV/0!, #VALUE!, #NAME?, #N/A and other Excel errors",
    "broken_sheet_ref": "Formulas pointing at a sheet that does not exist in the workbook",
    "hardcoded_in_formula_row": "Typed-in numbers sitting between formulas in the same row",
    "magic_number": "Numeric constants typed inside formulas instead of referenced from an assumptions cell",
    "inconsistent_row_formula": "A formula that breaks the pattern of the other formulas in its row",
    "inconsistent_column_formula": "A formula that breaks the pattern of the other formulas in its column",
    "circular_reference": "Cells that depend on themselves, directly or through a chain",
    "balance_sheet_imbalance": "Total assets not equal to total liabilities plus equity",
    "hidden_sheet": "Hidden or very hidden worksheets",
    "hidden_rows_cols": "Hidden rows or columns",
    "external_link": "Links to other workbooks",
    "broken_defined_name": "Defined names (named ranges) whose reference is #REF!",
}

# ---------------------------------------------------------------- helpers

def _is_year(v) -> bool:
    return isinstance(v, (int, float)) and float(v).is_integer() and 1900 <= v <= 2100


def _neighbors(cells: list[Cell], axis: str):
    """Yield (prev, cell, next) along a row/column using positional adjacency (gap of 1 allowed? no)."""
    idx = (lambda c: c.col) if axis == "row" else (lambda c: c.row)
    by = {idx(c): c for c in cells}
    for c in cells:
        yield by.get(idx(c) - 1), c, by.get(idx(c) + 1)


def _depends_on_error(wb: Workbook, cell: Cell) -> bool:
    for ref in find_refs(cell.formula or ""):
        if ref.external:
            continue
        sh = wb.sheet(ref.sheet or cell.sheet)
        if sh is None:
            return True
        if ref.cells_count > 5000:
            continue
        for r, c in ref.cells():
            t = sh.get(r, c)
            if t is not None and t.error:
                return True
    return False


# ---------------------------------------------------------------- broken formulas

def check_broken_formulas(wb: Workbook) -> list[Finding]:
    out: list[Finding] = []
    for cell in wb.all_cells():
        f = cell.formula
        errs = errors_in_formula(f) if f else []
        if errs:
            sev = "critical" if "#REF!" in errs else "high"
            out.append(Finding("broken_formula", sev, cell.sheet, cell.address,
                               f"Formula contains {', '.join(errs)}", f))
            continue
        err = cell.error
        if err and f and _EXT_RE.search(f):
            continue  # unresolved external links show #N/A; reported by external_link
        if err and f and _depends_on_error(wb, cell):
            continue  # propagated from an upstream error; report the root only
        if err:
            if f:
                out.append(Finding("broken_formula", "high", cell.sheet, cell.address,
                                   f"Formula evaluates to {err} (cached value)", f))
            elif isinstance(cell.value, str):
                out.append(Finding("broken_formula", "high", cell.sheet, cell.address,
                                   f"Cell contains the error value {err}", ""))
    return out


def check_broken_sheet_refs(wb: Workbook) -> list[Finding]:
    out: list[Finding] = []
    names = {n.lower() for n in wb.sheet_names}
    for cell in wb.all_cells():
        f = cell.formula
        if not f:
            continue
        missing = sorted({r.sheet for r in find_refs(f)
                          if r.sheet and not r.external and r.sheet.lower() not in names})
        if missing:
            from ..formulas import strip_strings
            body = strip_strings(f)
            missing = sorted({next((m for m in re.findall(r"'((?:[^']|'')+)'!", body) if m.lower() == x.lower()), x) for x in missing})
        if missing and "#REF!" not in f.upper():
            out.append(Finding("broken_sheet_ref", "critical", cell.sheet, cell.address,
                               "Formula references missing sheet " + ", ".join(f"'{m}'" for m in missing), f))
    return out


# ---------------------------------------------------------------- hardcodes

def check_hardcoded_in_formula_region(wb: Workbook) -> list[Finding]:
    out: list[Finding] = []
    seen: set[tuple[str, int, int]] = set()
    for sh in wb.sheets:
        for axis, groups in (("row", sh.rows()),):  # rows only: vertical stacks mix inputs and calcs
            for _, cells in groups.items():
                formulas = [c for c in cells if c.is_formula]
                if len(formulas) < 2:
                    continue
                pos = (lambda c: c.col) if axis == "row" else (lambda c: c.row)
                for prev, c, nxt in _neighbors(cells, axis):
                    if not c.is_number or _is_year(c.value):
                        continue
                    key = (sh.name, c.row, c.col)
                    if key in seen:
                        continue
                    left = prev is not None and prev.is_formula
                    right = nxt is not None and nxt.is_formula
                    if not (left and right):
                        continue
                    why = f"between formulas in the same {axis}"
                    seen.add(key)
                    label = sh.label_for_row(c.row)
                    what = f"'{label}' " if label else ""
                    sev = "high"
                    note = f"value={c.value}"
                    header = _column_header(sh, c)
                    if (c.font_rgb or "") in _INPUT_FONT_RGB:
                        sev = "low"
                        note += "; blue input font"
                    elif header and _INPUT_HEADER_RE.search(header):
                        sev = "low"
                        note += f"; in a column headed '{header}'"
                    msg = f"Hardcoded {c.value!r} {what}{why}"
                    if sev == "low":
                        msg += " (looks like an input: " + note.split("; ", 1)[1] + ")"
                    out.append(Finding("hardcoded_in_formula_row", sev, sh.name, c.address, msg, note))
    return out


def _formula_share(cells: list[Cell]) -> float:
    numeric_or_formula = [c for c in cells if c.is_formula or c.is_number]
    if not numeric_or_formula:
        return 0.0
    return sum(1 for c in numeric_or_formula if c.is_formula) / len(numeric_or_formula)


_BENIGN = {"0", "1", "2", "12", "100", "365", "4", "0.0", "1.0"}


def check_magic_numbers(wb: Workbook, ignore: set[str] | None = None) -> list[Finding]:
    ignore = _BENIGN | (ignore or set())
    out: list[Finding] = []
    for cell in wb.all_cells():
        f = cell.formula
        if not f or errors_in_formula(f):
            continue
        lits = [lit for lit, _ in numeric_literals(f) if lit not in ignore and not _is_year_lit(lit)]
        if lits:
            uniq = list(dict.fromkeys(lits))
            out.append(Finding("magic_number", "low", cell.sheet, cell.address,
                               "Formula contains hardcoded constant " + ", ".join(uniq), f))
    return out


def _is_year_lit(lit: str) -> bool:
    try:
        return _is_year(float(lit))
    except ValueError:
        return False


def _column_header(sh: Sheet, c: Cell) -> str | None:
    """Nearest text cell above c in the same column (the column header)."""
    for r in range(c.row - 1, 0, -1):
        t = sh.get(r, c.col)
        if t is not None and t.is_text and t.value.strip():
            return t.value.strip()
    return None


# ---------------------------------------------------------------- consistency

_INPUT_HEADER_RE = re.compile(
    r"\b(inputs?|assumptions?|drivers?|ytm|yield|coupon|spread|growth rate|discount rate)\b", re.I)
_INPUT_FONT_RGB = {"FF0000FF", "0000FFFF", "FF0070C0", "FF00B0F0", "FF1F4E79"}


def _blank(cell: Cell | None) -> bool:
    return cell is None or (isinstance(cell.value, str) and not cell.value.strip())


_LABEL_RE = re.compile(r"^(?:fy\s*)?(?:(?:19|20)\d{2}\s*[ae]?|[1-4]?q\s*[1-4]|(?:jan|feb|mar|apr|may|jun|jul|aug|sep|oct|nov|dec)[a-z]*\.?\s*\d{0,4}|year\s*\d+|yr\s*\d+|actuals?|forecasts?|hist(?:orical)?s?|budget|base|upside|downside)$", re.I)


def _spacer(cell: Cell | None) -> bool:
    """A blank cell, or a spacer holding only whitespace or a period label such as 'Forecast'."""
    if _blank(cell):
        return True
    return cell.is_text and bool(_LABEL_RE.match(cell.value.strip()))


def _after_spacer(cells: list[Cell], fs: list[Cell], axis: str) -> set[int]:
    """ids of formulas whose neighbour one step back is a blank/spacer and that follow an earlier formula.

    Example: historical years in D:F, a blank column G, forecast years in H:J. H is the first forecast
    column; it usually looks back across the gap or averages the history, so it differs on purpose.
    """
    idx = (lambda c: c.col) if axis == "row" else (lambda c: c.row)
    by = {(c.row, c.col): c for c in cells}
    ordered = sorted(fs, key=idx)
    out: set[int] = set()
    for i, c in enumerate(ordered):
        if i == 0 or idx(c) - idx(ordered[i - 1]) < 2:
            continue
        prev_pos = idx(c) - 1
        between = by.get((c.row, prev_pos)) if axis == "row" else by.get((prev_pos, c.col))
        if _spacer(between):
            out.add(id(c))
    return out


def _is_block_total(c: Cell, cells: list[Cell], axis: str) -> bool:
    """True if the formula is SUM(...) of the block of cells just above it (column) or left of it (row)."""
    f = (c.formula or "").replace(" ", "").upper()
    m = re.match(r"^=(?:SUM|SUBTOTAL\(\d+,)\((.+?)\)\)?$", f)
    if not f.startswith("=SUM(") and not f.startswith("=SUBTOTAL("):
        return False
    from openpyxl.utils.cell import coordinate_to_tuple, column_index_from_string
    body = f[f.index("(") + 1:]
    if f.startswith("=SUBTOTAL("):
        body = body.split(",", 1)[1] if "," in body else ""
    body = body.rstrip(")")
    for part in body.split(","):
        part = part.split("!")[-1].replace("$", "")
        if ":" not in part:
            continue
        a, b = part.split(":", 1)
        try:
            r1, c1 = coordinate_to_tuple(a)
            r2, c2 = coordinate_to_tuple(b)
        except Exception:
            continue
        if axis == "col" and c1 == c2 == c.col and max(r1, r2) == c.row - 1:
            return True
        if axis == "row" and r1 == r2 == c.row and max(c1, c2) == c.col - 1:
            return True
    return False


def _pattern_check(groups: dict[int, list[Cell]], axis: str, check: str, severity: str) -> list[Finding]:
    out: list[Finding] = []
    for _, cells in groups.items():
        fs = [c for c in cells if c.is_formula and not errors_in_formula(c.formula or "")]
        if len(fs) < 3:
            continue
        pats = {id(c): normalize_formula(c.formula or "", c.row, c.col, c.sheet) for c in fs}
        counts = Counter(pats.values())
        top, top_n = counts.most_common(1)[0]
        if len(counts) < 2 or top_n < 2 or top_n / len(fs) < 0.5:
            continue
        ordered = sorted(fs, key=lambda c: c.col if axis == "row" else c.row)
        edges = {id(ordered[0]), id(ordered[-1])}
        edges |= _after_spacer(cells, fs, axis)  # first column after a blank spacer often differs on purpose
        for c in ordered:
            if id(c) in edges:
                continue  # first/last formula in a line often differs on purpose (opening balance, terminal year)
            p = pats[id(c)]
            if p == top or counts[p] > 1:
                continue  # a repeated alternative pattern is probably intentional (e.g. actuals vs forecast)
            if _is_block_total(c, cells, axis):
                continue  # a SUM total at the end of a block is supposed to differ from the block
            out.append(Finding(check, severity, c.sheet, c.address,
                               f"Formula differs from the other {top_n} formulas in its {axis}",
                               c.formula or ""))
    return out


def check_inconsistent_rows(wb: Workbook) -> list[Finding]:
    out: list[Finding] = []
    for sh in wb.sheets:
        out += _pattern_check(sh.rows(), "row", "inconsistent_row_formula", "high")
    return out


def check_inconsistent_columns(wb: Workbook) -> list[Finding]:
    out: list[Finding] = []
    for sh in wb.sheets:
        out += _pattern_check(sh.cols(), "col", "inconsistent_column_formula", "medium")
    return out


# ---------------------------------------------------------------- circular refs

def build_graph(wb: Workbook) -> dict[tuple[str, int, int], set[tuple[str, int, int]]]:
    graph: dict[tuple[str, int, int], set[tuple[str, int, int]]] = {}
    formula_cells = {(c.sheet.lower(), c.row, c.col) for c in wb.all_cells() if c.is_formula}
    for cell in wb.all_cells():
        f = cell.formula
        if not f:
            continue
        node = (cell.sheet.lower(), cell.row, cell.col)
        deps: set[tuple[str, int, int]] = set()
        for ref in find_refs(f):
            if ref.external:
                continue
            target_sheet = (ref.sheet or cell.sheet).lower()
            if wb.sheet(target_sheet) is None:
                continue
            if ref.cells_count > 5000:
                # large range: only depend on formula cells inside it (constants cannot loop)
                for key in formula_cells:
                    if key[0] == target_sheet and ref.r1 <= key[1] <= ref.r2 and ref.c1 <= key[2] <= ref.c2:
                        deps.add(key)
                continue
            for r, c in ref.cells():
                k = (target_sheet, r, c)
                if k in formula_cells:
                    deps.add(k)
        graph[node] = deps
    return graph


def find_cycles(graph: dict) -> list[list]:
    """Tarjan SCC; returns components that are cycles (size>1 or self-loop)."""
    index = 0
    stack: list = []
    on_stack: set = set()
    idx: dict = {}
    low: dict = {}
    result: list[list] = []

    import sys
    sys.setrecursionlimit(max(sys.getrecursionlimit(), 100000))

    def strong(v):
        nonlocal index
        # iterative Tarjan
        work = [(v, iter(graph.get(v, ())))]
        idx[v] = low[v] = index
        index += 1
        stack.append(v)
        on_stack.add(v)
        while work:
            node, it = work[-1]
            advanced = False
            for w in it:
                if w not in idx:
                    idx[w] = low[w] = index
                    index += 1
                    stack.append(w)
                    on_stack.add(w)
                    work.append((w, iter(graph.get(w, ()))))
                    advanced = True
                    break
                elif w in on_stack:
                    low[node] = min(low[node], idx[w])
            if advanced:
                continue
            work.pop()
            if work:
                parent = work[-1][0]
                low[parent] = min(low[parent], low[node])
            if low[node] == idx[node]:
                comp = []
                while True:
                    w = stack.pop()
                    on_stack.discard(w)
                    comp.append(w)
                    if w == node:
                        break
                if len(comp) > 1 or node in graph.get(node, ()):
                    result.append(comp)

    for v in list(graph):
        if v not in idx:
            strong(v)
    return result


def check_circular_references(wb: Workbook) -> list[Finding]:
    graph = build_graph(wb)
    out: list[Finding] = []
    real_names = {s.name.lower(): s.name for s in wb.sheets}
    for comp in find_cycles(graph):
        comp = sorted(comp, key=lambda k: (k[0], k[1], k[2]))
        members = ", ".join(f"{real_names.get(s, s)}!{addr(r, c)}" for s, r, c in comp[:6])
        more = f" (+{len(comp) - 6} more)" if len(comp) > 6 else ""
        s, r, c = comp[0]
        out.append(Finding("circular_reference", "medium", real_names.get(s, s), addr(r, c),
                           f"Circular reference: {len(comp)} cell(s) depend on each other: {members}{more}",
                           "Intentional if the workbook uses iterative calculation (e.g. interest on average debt)."))
    return out


# ---------------------------------------------------------------- balance sheet

_TOTAL_ASSETS = re.compile(r"^\s*total\s+assets\s*$", re.I)
_TOTAL_LE = re.compile(
    r"^\s*total\s+(liabilities\s*(\+|and|&)\s*(shareholders'?s?\s+|stockholders'?s?\s+|owners'?s?\s+)?equity"
    r"|(shareholders'?s?\s+|stockholders'?s?\s+)?equity\s*(\+|and|&)\s*liabilities)\s*$",
    re.I,
)
_BS_CHECK = re.compile(r"^\s*(balance\s*sheet\s*(check|balance|balances\??)|bs\s*check|balance\s*check|check\s*\(?balance\)?)\s*:?\s*$", re.I)


def _num(cell: Cell | None):
    if cell is None:
        return None
    if cell.is_number:
        return float(cell.value)
    if cell.is_formula and isinstance(cell.cached, (int, float)) and not isinstance(cell.cached, bool):
        return float(cell.cached)
    return None


def _label_cells(sh: Sheet):
    for (r, c), cell in sh.cells.items():
        if cell.is_text:
            yield r, c, cell.value


def _fmt(x: float) -> str:
    return f"{x:,.4f}".rstrip("0").rstrip(".")


def check_balance_sheet(wb: Workbook) -> list[Finding]:
    out: list[Finding] = []
    evaluated_any = False
    candidates = 0
    for sh in wb.sheets:
        labels = list(_label_cells(sh))
        assets_rows = sorted({r for r, c, v in labels if _TOTAL_ASSETS.match(v)})
        le_rows = sorted({r for r, c, v in labels if _TOTAL_LE.match(v)})
        for ar in assets_rows:
            below = [r for r in le_rows if r > ar]
            if not below:
                continue
            lr = below[0]
            cols = sorted({c for (r, c) in sh.cells if r in (ar, lr)})
            for col in cols:
                a = _num(sh.get(ar, col))
                l = _num(sh.get(lr, col))
                if a is None or l is None:
                    continue
                candidates += 1
                evaluated_any = True
                diff = a - l
                if abs(diff) > max(0.01, 1e-6 * max(abs(a), abs(l))):
                    out.append(Finding("balance_sheet_imbalance", "critical", sh.name, addr(lr, col),
                                       f"Balance sheet off by {_fmt(abs(diff))}: total assets {_fmt(a)} vs total liabilities + equity {_fmt(l)}",
                                       f"Total assets at {addr(ar, col)}, total L+E at {addr(lr, col)}"))
        # explicit balance check rows
        for r, c, v in labels:
            if _BS_CHECK.match(v):
                for (rr, cc), cell in sh.cells.items():
                    if rr != r or cc <= c:
                        continue
                    val = _num(cell)
                    if val is None:
                        continue
                    candidates += 1
                    if abs(val) > 0.01 and not any(f.sheet == sh.name and f.cell == addr(rr, cc) for f in out):
                        # don't duplicate if the direct comparison already flagged this column
                        col_letter = get_column_letter(cc)
                        if any(f.sheet == sh.name and re.sub(r"\d+$", "", f.cell) == col_letter
                               and f.check == "balance_sheet_imbalance" for f in out):
                            continue
                        out.append(Finding("balance_sheet_imbalance", "critical", sh.name, addr(rr, cc),
                                           f"Balance sheet check '{v.strip()}' is {_fmt(val)}, not zero", ""))
    if candidates == 0:
        has_labels = any(_TOTAL_ASSETS.match(v) for sh in wb.sheets for _, _, v in _label_cells(sh))
        if has_labels and not wb.has_cached_values:
            out.append(Finding("balance_sheet_imbalance", "info", wb.sheets[0].name if wb.sheets else "", "",
                               "Balance sheet totals found but the file has no saved calculated values; open and save it in Excel or LibreOffice to enable the balance check", ""))
    return out


# ---------------------------------------------------------------- defined names

def check_defined_names(wb: Workbook) -> list[Finding]:
    out: list[Finding] = []
    for name, refers, scope in wb.defined_name_refs:
        if "#REF!" in (refers or "").upper():
            where = f" (sheet '{scope}')" if scope else ""
            out.append(Finding("broken_defined_name", "high", "defined name " + name + (f" ({scope})" if scope else ""), "",
                               f"Defined name '{name}'{where} refers to #REF!", "=" + refers if not refers.startswith("=") else refers))
    return out


# ---------------------------------------------------------------- hidden / external

def _ranges(nums: list[int]) -> str:
    if not nums:
        return ""
    nums = sorted(set(nums))
    parts = []
    start = prev = nums[0]
    for n in nums[1:] + [None]:
        if n is not None and n == prev + 1:
            prev = n
            continue
        parts.append(str(start) if start == prev else f"{start}-{prev}")
        if n is not None:
            start = prev = n
    return ", ".join(parts)


def check_hidden_sheets(wb: Workbook) -> list[Finding]:
    out = []
    for sh in wb.sheets:
        if sh.state in ("hidden", "veryHidden"):
            sev = "high" if sh.state == "veryHidden" else "medium"
            n = len(sh.cells)
            state = "very hidden" if sh.state == "veryHidden" else "hidden"
            out.append(Finding("hidden_sheet", sev, sh.name, "",
                               f"Sheet '{sh.name}' is {state} ({n} non-empty cells)", ""))
    return out


def check_hidden_rows_cols(wb: Workbook) -> list[Finding]:
    out = []
    for sh in wb.sheets:
        if sh.hidden_rows:
            out.append(Finding("hidden_rows_cols", "low", sh.name, f"{sh.hidden_rows[0]}:{sh.hidden_rows[-1]}",
                               f"Hidden rows: {_ranges(sh.hidden_rows)}", ""))
        if sh.hidden_cols:
            out.append(Finding("hidden_rows_cols", "low", sh.name, f"{sh.hidden_cols[0]}:{sh.hidden_cols[-1]}",
                               "Hidden columns: " + ", ".join(sh.hidden_cols), ""))
    return out


_EXT_RE = re.compile(r"\[[^\]]+\]")


def check_external_links(wb: Workbook) -> list[Finding]:
    out = []
    for link in wb.external_links:
        out.append(Finding("external_link", "medium", "", "", f"Workbook links to external file: {link}", ""))
    for cell in wb.all_cells():
        f = cell.formula
        if f and _EXT_RE.search(f):
            out.append(Finding("external_link", "medium", cell.sheet, cell.address,
                               "Formula links to another workbook", f))
    return out


ALL_CHECKS = [
    check_broken_formulas,
    check_broken_sheet_refs,
    check_hardcoded_in_formula_region,
    check_magic_numbers,
    check_inconsistent_rows,
    check_inconsistent_columns,
    check_circular_references,
    check_balance_sheet,
    check_hidden_sheets,
    check_hidden_rows_cols,
    check_external_links,
    check_defined_names,
]
