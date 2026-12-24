"""Formula tokenising and reference parsing (no Excel evaluation needed)."""
from __future__ import annotations

import re
from dataclasses import dataclass

ERROR_CODES = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NULL!", "#NUM!", "#GETTING_DATA", "#SPILL!", "#CALC!")

_CELL = r"\$?[A-Za-z]{1,3}\$?\d{1,7}"
_SHEET = r"(?:'(?:[^']|'')+'|[A-Za-z_\\][A-Za-z0-9_.]*)"
_BOOK = r"(?:\[[^\]]+\])"
_PREFIX = rf"(?:(?P<book>{_BOOK})?(?P<sheet>{_SHEET})!)?"
_REF_RE = re.compile(
    rf"(?<![A-Za-z0-9_.]){_PREFIX}"
    rf"(?:(?P<c1>{_CELL})(?::(?P<c2>{_CELL}))?"
    rf"|(?P<col1>\$?[A-Za-z]{{1,3}}):(?P<col2>\$?[A-Za-z]{{1,3}})"
    rf"|(?P<row1>\$?\d+):(?P<row2>\$?\d+))"
    rf"(?![A-Za-z0-9_(])"
)
_CELL_RE = re.compile(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$")


def col_to_num(col: str) -> int:
    n = 0
    for ch in col.upper():
        n = n * 26 + (ord(ch) - 64)
    return n


def num_to_col(n: int) -> str:
    s = ""
    while n:
        n, r = divmod(n - 1, 26)
        s = chr(65 + r) + s
    return s


@dataclass
class Token:
    kind: str  # str | ref | other
    text: str


def tokenize(formula: str) -> list[Token]:
    """Split a formula into string literals, reference-ish chunks and everything else."""
    tokens: list[Token] = []
    buf = ""
    i = 0
    n = len(formula)
    while i < n:
        ch = formula[i]
        if ch == '"':
            if buf:
                tokens.append(Token("other", buf))
                buf = ""
            j = i + 1
            while j < n:
                if formula[j] == '"':
                    if j + 1 < n and formula[j + 1] == '"':
                        j += 2
                        continue
                    break
                j += 1
            tokens.append(Token("str", formula[i : j + 1]))
            i = j + 1
            continue
        buf += ch
        i += 1
    if buf:
        tokens.append(Token("other", buf))
    return tokens


def strip_strings(formula: str) -> str:
    return "".join(t.text if t.kind != "str" else '""' for t in tokenize(formula))


@dataclass
class Ref:
    sheet: str | None
    book: str | None
    r1: int
    c1: int
    r2: int
    c2: int
    text: str

    @property
    def external(self) -> bool:
        return self.book is not None

    @property
    def cells_count(self) -> int:
        return (self.r2 - self.r1 + 1) * (self.c2 - self.c1 + 1)

    def cells(self, limit: int = 20000):
        if self.cells_count > limit:
            return
        for r in range(self.r1, self.r2 + 1):
            for c in range(self.c1, self.c2 + 1):
                yield r, c


def _parse_cell(s: str) -> tuple[int, int]:
    m = _CELL_RE.match(s)
    assert m
    return int(m.group(4)), col_to_num(m.group(2))


def _clean_sheet(s: str | None) -> str | None:
    if s is None:
        return None
    if s.startswith("'") and s.endswith("'"):
        s = s[1:-1].replace("''", "'")
    return s


def find_refs(formula: str, max_row: int = 1_048_576, max_col: int = 16_384) -> list[Ref]:
    """Return A1-style references in a formula, ignoring string literals."""
    refs: list[Ref] = []
    if not formula:
        return refs
    body = formula[1:] if formula.startswith("=") else formula
    for tok in tokenize(body):
        if tok.kind == "str":
            continue
        for m in _REF_RE.finditer(tok.text):
            sheet = _clean_sheet(m.group("sheet"))
            book = m.group("book")
            if m.group("c1"):
                r1, c1 = _parse_cell(m.group("c1"))
                if m.group("c2"):
                    r2, c2 = _parse_cell(m.group("c2"))
                else:
                    r2, c2 = r1, c1
            elif m.group("col1"):
                c1 = col_to_num(m.group("col1").replace("$", ""))
                c2 = col_to_num(m.group("col2").replace("$", ""))
                r1, r2 = 1, max_row
            else:
                r1 = int(m.group("row1").replace("$", ""))
                r2 = int(m.group("row2").replace("$", ""))
                c1, c2 = 1, max_col
            if c1 > max_col or c2 > max_col or r1 > max_row or r2 > max_row:
                continue
            refs.append(Ref(sheet, book, min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2), m.group(0)))
    return refs


def errors_in_formula(formula: str) -> list[str]:
    body = strip_strings(formula or "")
    return [e for e in ERROR_CODES if e in body.upper()]


_NUM_LIT = re.compile(r"(?<![A-Za-z0-9_.$])(\d+(?:\.\d+)?|\.\d+)(?![A-Za-z0-9_.])")


def numeric_literals(formula: str) -> list[tuple[str, int]]:
    """Numeric constants typed inside a formula, with their position. Skips refs and strings."""
    body = formula[1:] if formula.startswith("=") else formula
    out: list[tuple[str, int]] = []
    for tok in tokenize(body):
        if tok.kind == "str":
            continue
        text = tok.text
        masked = list(text)
        for m in _REF_RE.finditer(text):
            for k in range(m.start(), m.end()):
                masked[k] = " "
        masked_s = "".join(masked)
        for m in _NUM_LIT.finditer(masked_s):
            # skip scientific notation exponent digits already covered; skip numbers after 'E' in 1E5
            if m.start() > 0 and masked_s[m.start() - 1] in "eE" and m.start() > 1 and masked_s[m.start() - 2].isdigit():
                continue
            out.append((m.group(1), m.start()))
    return out


def normalize_formula(formula: str, row: int, col: int, sheet: str | None = None) -> str:
    """Convert a formula to a position-independent pattern (R1C1-like) so copies across a row compare equal."""
    body = formula[1:] if formula.startswith("=") else formula
    parts: list[str] = []
    current_sheet = sheet
    for tok in tokenize(body):
        if tok.kind == "str":
            parts.append(tok.text)
            continue
        text = tok.text

        def repl(m: re.Match) -> str:
            sheet = m.group("sheet") or ""
            book = m.group("book") or ""
            prefix = f"{book}{sheet}!" if (sheet or book) else ""
            if sheet and not book and current_sheet is not None:
                # 'Models'!E5 on sheet Models is the same reference as E5
                sname = sheet[1:-1].replace("''", "'") if sheet.startswith("'") else sheet
                if sname.lower() == current_sheet.lower():
                    prefix = ""

            def one(cell: str) -> str:
                mm = _CELL_RE.match(cell)
                assert mm
                cabs, cname, rabs, rnum = mm.groups()
                c = col_to_num(cname)
                r = int(rnum)
                rs = f"R{r}" if rabs else ("R" if r == row else f"R[{r - row}]")
                cs = f"C{c}" if cabs else ("C" if c == col else f"C[{c - col}]")
                return rs + cs

            if m.group("c1"):
                s = one(m.group("c1"))
                if m.group("c2"):
                    s += ":" + one(m.group("c2"))
                return prefix + s
            if m.group("col1"):
                def onecol(cn: str) -> str:
                    cabs = cn.startswith("$")
                    c = col_to_num(cn.replace("$", ""))
                    return f"C{c}" if cabs else ("C" if c == col else f"C[{c - col}]")
                return prefix + onecol(m.group("col1")) + ":" + onecol(m.group("col2"))
            def onerow(rn: str) -> str:
                rabs = rn.startswith("$")
                r = int(rn.replace("$", ""))
                return f"R{r}" if rabs else ("R" if r == row else f"R[{r - row}]")
            return prefix + onerow(m.group("row1")) + ":" + onerow(m.group("row2"))

        parts.append(_REF_RE.sub(repl, text))
    return re.sub(r"\s+", "", "".join(parts)).upper()
