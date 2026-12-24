import pytest

from deal_model_audit import audit
from conftest import checks_at, make_wb


def test_hardcoded_between_formulas(tmp_path):
    p = make_wb(tmp_path, {"IS": {"B3": "Revenue", "C3": 100, "D3": "=C3*1.1", "E3": 130, "F3": "=E3*1.1", "G3": "=F3*1.1"}})
    assert checks_at(audit(p), "hardcoded_in_formula_row") == ["IS!E3"]


def test_actuals_then_forecasts_not_flagged(tmp_path):
    p = make_wb(tmp_path, {"IS": {"C3": 100, "D3": 110, "E3": "=D3*1.1", "F3": "=E3*1.1", "G3": "=F3*1.1"}})
    assert checks_at(audit(p), "hardcoded_in_formula_row") == []


def test_years_not_flagged_as_hardcodes(tmp_path):
    p = make_wb(tmp_path, {"IS": {"C2": "=B2", "D2": 2027, "E2": "=D2"}})
    assert checks_at(audit(p), "hardcoded_in_formula_row") == []


def test_input_column_not_flagged_vertically(tmp_path):
    p = make_wb(tmp_path, {"R": {"C3": "=A1", "C4": 8, "C5": "=C4*2"}})
    assert checks_at(audit(p), "hardcoded_in_formula_row") == []


def test_ref_error_in_formula_is_critical(tmp_path):
    p = make_wb(tmp_path, {"S": {"A1": "=B1+#REF!"}})
    f = [f for f in audit(p).findings if f.check == "broken_formula"]
    assert len(f) == 1 and f[0].severity == "critical" and f[0].cell == "A1"


def test_error_value_literal_cell(tmp_path):
    p = make_wb(tmp_path, {"S": {"A1": "#DIV/0!"}})
    assert checks_at(audit(p), "broken_formula") == ["S!A1"]


def test_missing_sheet_reference(tmp_path):
    p = make_wb(tmp_path, {"BS": {"E4": "='Old BS'!E4"}, "IS": {"A1": 1}})
    f = [f for f in audit(p).findings if f.check == "broken_sheet_ref"]
    assert len(f) == 1 and "Old BS" in f[0].message and f[0].severity == "critical"


def test_existing_sheet_reference_ok(tmp_path):
    p = make_wb(tmp_path, {"BS": {"E4": "=IS!E4"}, "IS": {"E4": 1}})
    assert checks_at(audit(p), "broken_sheet_ref") == []


def test_inconsistent_row_formula(tmp_path):
    p = make_wb(tmp_path, {"IS": {"C5": "=C3*0.04", "D5": "=D3*0.04", "E5": "=E4*0.04", "F5": "=F3*0.04", "G5": "=G3*0.04"}})
    assert checks_at(audit(p), "inconsistent_row_formula") == ["IS!E5"]


def test_inconsistent_edge_formula_ignored(tmp_path):
    # first formula differs (opening balance) -> not flagged
    p = make_wb(tmp_path, {"IS": {"C5": "=B5", "D5": "=C3*2", "E5": "=D3*2", "F5": "=E3*2", "G5": "=F3*2"}})
    assert checks_at(audit(p), "inconsistent_row_formula") == []


def test_two_formula_row_not_judged(tmp_path):
    p = make_wb(tmp_path, {"IS": {"C5": "=C3*2", "D5": "=D4*2"}})
    assert checks_at(audit(p), "inconsistent_row_formula") == []


def test_inconsistent_column_formula(tmp_path):
    p = make_wb(tmp_path, {"S": {"C3": "=B3*2", "C4": "=B4*2", "C5": "=B5+2", "C6": "=B6*2", "C7": "=B7*2"}})
    assert checks_at(audit(p), "inconsistent_column_formula") == ["S!C5"]


def test_magic_number(tmp_path):
    p = make_wb(tmp_path, {"S": {"C3": "=B3*1.07", "C4": "=B4*Assumptions"}})
    locs = checks_at(audit(p), "magic_number")
    assert locs == ["S!C3"]


def test_magic_number_ignores_benign_constants(tmp_path):
    p = make_wb(tmp_path, {"S": {"C3": "=B3/12", "C4": "=B4*(1+D4)", "C5": "=B5/365"}})
    assert checks_at(audit(p), "magic_number") == []


def test_circular_self_reference(tmp_path):
    p = make_wb(tmp_path, {"S": {"C19": "=C17-C18+C19*0", "C17": 1, "C18": 1}})
    assert checks_at(audit(p), "circular_reference") == ["S!C19"]


def test_circular_chain_across_sheets(tmp_path):
    p = make_wb(tmp_path, {"A": {"A1": "=B!A1+1"}, "B": {"A1": "=A!A2"}, "C": {}})
    wb_cells = None
    # A2 depends on A1
    import openpyxl
    wb = openpyxl.load_workbook(p); wb["A"]["A2"] = "=A1*2"; wb.save(p)
    f = [f for f in audit(p).findings if f.check == "circular_reference"]
    assert len(f) == 1 and "3 cell(s)" in f[0].message


def test_no_circular_in_chain(tmp_path):
    p = make_wb(tmp_path, {"A": {"A1": 1, "A2": "=A1*2", "A3": "=SUM(A1:A2)"}})
    assert checks_at(audit(p), "circular_reference") == []


def test_range_dependency_cycle(tmp_path):
    p = make_wb(tmp_path, {"A": {"A1": "=SUM(B1:B3)", "B2": "=A1/2"}})
    assert checks_at(audit(p), "circular_reference") == ["A!A1"]


def test_balance_sheet_imbalance_from_inputs(tmp_path):
    p = make_wb(tmp_path, {"BS": {"B6": "Total assets", "C6": 100, "D6": 110,
                                  "B10": "Total liabilities + equity", "C10": 100, "D10": 108.8}})
    f = [f for f in audit(p).findings if f.check == "balance_sheet_imbalance"]
    assert [x.cell for x in f] == ["D10"]
    assert "1.2" in f[0].message and f[0].severity == "critical"


def test_balance_sheet_balanced_inputs(tmp_path):
    p = make_wb(tmp_path, {"BS": {"B6": "Total Assets", "C6": 100,
                                  "B10": "Total equity and liabilities", "C10": 100}})
    assert checks_at(audit(p), "balance_sheet_imbalance") == []


def test_balance_check_row_nonzero(tmp_path):
    p = make_wb(tmp_path, {"BS": {"B12": "Balance sheet check", "C12": 0, "D12": 5}})
    assert checks_at(audit(p), "balance_sheet_imbalance") == ["BS!D12"]


def test_balance_sheet_without_cached_values_reports_info(tmp_path):
    p = make_wb(tmp_path, {"BS": {"B6": "Total assets", "C6": "=SUM(C3:C5)",
                                  "B10": "Total liabilities + equity", "C10": "=C8+C9"}})
    f = [f for f in audit(p).findings if f.check == "balance_sheet_imbalance"]
    assert len(f) == 1 and f[0].severity == "info"


def test_hidden_sheets(tmp_path):
    p = make_wb(tmp_path, {"Main": {"A1": 1}, "Adjustments": {"A1": 2}, "Support": {"A1": 3}},
                hidden={"Adjustments": "hidden", "Support": "veryHidden"})
    f = {f.sheet: f for f in audit(p).findings if f.check == "hidden_sheet"}
    assert f["Adjustments"].severity == "medium"
    assert f["Support"].severity == "high" and "very hidden" in f["Support"].message


def test_hidden_rows_and_cols(tmp_path):
    p = make_wb(tmp_path, {"S": {"A1": 1, "A2": 2, "A3": 3, "B1": 4}},
                hidden_rows={"S": [2, 3]}, hidden_cols={"S": ["B"]})
    f = [f for f in audit(p).findings if f.check == "hidden_rows_cols"]
    msgs = sorted(x.message for x in f)
    assert msgs == ["Hidden columns: B", "Hidden rows: 2-3"]


def test_external_link_in_formula(tmp_path):
    p = make_wb(tmp_path, {"S": {"C9": "=[1]Comps!B4", "C10": "='[Budget.xlsx]Plan'!C3"}})
    assert checks_at(audit(p), "external_link") == ["S!C10", "S!C9"]
