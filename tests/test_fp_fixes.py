"""Unit tests for the false-positive fixes and the defined-names check."""
import openpyxl

from conftest import make_wb, checks_at
from deal_model_audit import audit
from deal_model_audit.formulas import normalize_formula


def test_same_sheet_prefix_is_ignored_in_pattern():
    assert normalize_formula("=D4*(1+Models!E5)", 4, 5, "Models") == normalize_formula("=C4*(1+D5)", 4, 4, "Models")
    # a prefix naming another sheet still counts
    assert normalize_formula("=D4*(1+Other!E5)", 4, 5, "Models") != normalize_formula("=C4*(1+D5)", 4, 4, "Models")


def test_first_forecast_column_after_blank_spacer_is_not_flagged(tmp_path):
    p = make_wb(tmp_path, {"BS": {
        "D5": "=D4*2", "E5": "=E4*2", "F5": "=F4*2",
        "H5": "=F5+H6", "I5": "=H5+I6", "J5": "=I5+J6",
    }})
    assert checks_at(audit(p), "inconsistent_row_formula") == []


def test_real_inconsistency_after_spacer_still_flagged(tmp_path):
    p = make_wb(tmp_path, {"BS": {
        "C5": "=B5+C6", "D5": "=C5+D6", "E5": "=D5+E6", "F5": "=E5+F6",
        "H5": "=F5+H6", "I5": "=H5+I6", "J5": "=I5+J6", "K5": "=K4*K6", "L5": "=K5+L6", "M5": "=L5+M6",
    }})
    assert checks_at(audit(p), "inconsistent_row_formula") == ["BS!K5"]


def test_sum_total_in_column_is_not_flagged(tmp_path):
    cells = {f"C{r}": f"=A{r}*B{r}" for r in range(3, 10)}
    cells.update({f"D{r}": f"=A{r}*B{r}" for r in range(3, 10)})
    cells["C10"] = "=SUM(C3:C9)"
    cells["D10"] = "=SUM(D3:D9)"
    cells["C12"] = "=A12*B12"
    cells["D12"] = "=A12*B12"
    p = make_wb(tmp_path, {"Debt": cells})
    assert checks_at(audit(p), "inconsistent_column_formula") == []


def test_defined_name_with_ref_error(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "M"
    ws["A1"] = 1
    wb.defined_names["BadName"] = openpyxl.workbook.defined_name.DefinedName("BadName", attr_text="#REF!")
    wb.defined_names["GoodName"] = openpyxl.workbook.defined_name.DefinedName("GoodName", attr_text="M!$A$1")
    p = tmp_path / "dn.xlsx"
    wb.save(p)
    r = audit(str(p))
    got = [(f.location, f.severity) for f in r.findings if f.check == "broken_defined_name"]
    assert got == [("defined name BadName", "high")]


def test_blue_input_font_downgrades_hardcode(tmp_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "M"
    ws["A3"] = "Growth"
    ws["B3"] = "=B2*2"
    ws["C3"] = 0.05
    ws["C3"].font = openpyxl.styles.Font(color="FF0000FF")
    ws["D3"] = "=C3*2"
    ws["A4"] = "Revenue"
    ws["B4"] = "=B2*2"
    ws["C4"] = 99
    ws["D4"] = "=C4*2"
    p = tmp_path / "inp.xlsx"
    wb.save(p)
    r = audit(str(p))
    got = sorted((f.location, f.severity) for f in r.findings if f.check == "hardcoded_in_formula_row")
    assert got == [("M!C3", "low"), ("M!C4", "high")]
