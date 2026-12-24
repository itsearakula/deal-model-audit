"""Generate the synthetic sample models in examples/. All figures are made up.

Usage: python examples/make_examples.py
Then recalculate so cached values exist (needed for the balance-sheet check):
  soffice --headless --convert-to xlsx --outdir <tmp> examples/*.xlsx
"""
from __future__ import annotations

import os

from openpyxl import Workbook
from openpyxl.styles import Font

HERE = os.path.dirname(os.path.abspath(__file__))
YEARS = ["FY24A", "FY25A", "FY26E", "FY27E", "FY28E", "FY29E"]
COLS = "CDEFGH"  # one column per year
BLUE = Font(color="0000CC")
BOLD = Font(bold=True)


def header(ws, title):
    ws["B1"] = title
    ws["B1"].font = BOLD
    for col, y in zip(COLS, YEARS):
        ws[f"{col}2"] = y
        ws[f"{col}2"].font = BOLD


def assumptions(wb):
    ws = wb.active
    ws.title = "Assumptions"
    ws["B1"] = "Assumptions (synthetic)"; ws["B1"].font = BOLD
    rows = [
        ("Revenue growth", 0.08),
        ("EBITDA margin", 0.25),
        ("D&A % of revenue", 0.04),
        ("Tax rate", 0.25),
        ("Interest rate", 0.09),
        ("Capex % of revenue", 0.05),
        ("Receivable days", 45),
        ("Dividend payout", 0.30),
    ]
    for i, (label, val) in enumerate(rows, start=3):
        ws[f"B{i}"] = label
        ws[f"C{i}"] = val
        ws[f"C{i}"].font = BLUE
    ws.column_dimensions["B"].width = 28
    return ws


def income_statement(wb):
    ws = wb.create_sheet("IS")
    header(ws, "Income statement")
    labels = {3: "Revenue", 4: "EBITDA", 5: "D&A", 6: "EBIT", 7: "Interest", 8: "EBT", 9: "Tax", 10: "Net income"}
    for r, l in labels.items():
        ws[f"B{r}"] = l
    ws["C3"] = 1000; ws["D3"] = 1100
    ws["C3"].font = ws["D3"].font = BLUE
    for i, col in enumerate(COLS):
        p = COLS[i - 1] if i else None
        if i >= 2:
            ws[f"{col}3"] = f"={p}3*(1+Assumptions!$C$3)"
        ws[f"{col}4"] = f"={col}3*Assumptions!$C$4"
        ws[f"{col}5"] = f"={col}3*Assumptions!$C$5"
        ws[f"{col}6"] = f"={col}4-{col}5"
        ws[f"{col}7"] = f"=BS!{col}8*Assumptions!$C$7"
        ws[f"{col}8"] = f"={col}6-{col}7"
        ws[f"{col}9"] = f"={col}8*Assumptions!$C$6"
        ws[f"{col}10"] = f"={col}8-{col}9"
    ws.column_dimensions["B"].width = 22
    return ws


def balance_sheet(wb):
    ws = wb.create_sheet("BS")
    header(ws, "Balance sheet")
    labels = {3: "Cash", 4: "Receivables", 5: "Net PP&E", 6: "Total assets",
              8: "Debt", 9: "Equity", 10: "Total liabilities + equity", 12: "Balance sheet check"}
    for r, l in labels.items():
        ws[f"B{r}"] = l
    # opening balance sheet (FY24A inputs)
    ws["C3"], ws["C4"], ws["C5"] = 100, 120, 500
    ws["C8"], ws["C9"] = 300, 420
    for c in ("C3", "C4", "C5", "C8", "C9"):
        ws[c].font = BLUE
    for i, col in enumerate(COLS):
        ws[f"{col}6"] = f"=SUM({col}3:{col}5)"
        ws[f"{col}10"] = f"={col}8+{col}9"
        ws[f"{col}12"] = f"={col}6-{col}10"
        if i == 0:
            continue
        p = COLS[i - 1]
        ws[f"{col}4"] = f"=IS!{col}3*Assumptions!$C$9/365"
        ws[f"{col}5"] = f"={p}5+IS!{col}3*Assumptions!$C$8-IS!{col}5"
        ws[f"{col}8"] = f"={p}8"
        ws[f"{col}9"] = f"={p}9+IS!{col}10*(1-Assumptions!$C$10)"
        # cash is the plug: liabilities + equity less other assets
        ws[f"{col}3"] = f"={col}10-{col}4-{col}5"
    ws.column_dimensions["B"].width = 28
    return ws


def base_model() -> Workbook:
    wb = Workbook()
    wb.properties.creator = "deal-model-audit synthetic example generator"
    assumptions(wb)
    income_statement(wb)
    balance_sheet(wb)
    return wb


def make_clean():
    wb = base_model()
    wb.save(os.path.join(HERE, "clean_model.xlsx"))


def make_lbo():
    wb = base_model()
    IS = wb["IS"]
    BS = wb["BS"]

    # debt schedule with cash sweep and circular interest
    ds = wb.create_sheet("Debt")
    header(ds, "Debt schedule (LBO)")
    for r, l in {3: "Opening debt", 4: "Draw / (repay)", 5: "Closing debt", 6: "Interest", 7: "Cash sweep %"}.items():
        ds[f"B{r}"] = l
    ds["C3"] = 0
    ds["C5"] = 300
    ds["C5"].font = BLUE
    ds["C7"] = 0.5
    for i, col in enumerate(COLS):
        if i:
            p = COLS[i - 1]
            ds[f"{col}3"] = f"={p}5"
            ds[f"{col}4"] = f"=-MIN({col}3,MAX(0,{col}7*IS!{col}4))"
            ds[f"{col}5"] = f"={col}3+{col}4"
            ds[f"{col}7"] = f"={p}7"
        ds[f"{col}6"] = f"=({col}3+{col}5)/2*Assumptions!$C$7"
    # link BS debt and IS interest to the schedule
    for i, col in enumerate(COLS):
        BS[f"{col}8"] = f"=Debt!{col}5"
        IS[f"{col}7"] = f"=Debt!{col}6"

    # returns
    rt = wb.create_sheet("Returns")
    rt["B1"] = "Returns"; rt["B1"].font = BOLD
    rt["B3"] = "Entry equity"; rt["C3"] = 420; rt["C3"].font = BLUE
    rt["B4"] = "Exit EBITDA"; rt["C4"] = "=IS!H4"
    rt["B5"] = "Exit multiple"; rt["C5"] = 8; rt["C5"].font = BLUE
    rt["B6"] = "Exit equity value"; rt["C6"] = "=C4*C5-Debt!H5"
    rt["B7"] = "MOIC"; rt["C7"] = "=C6/C3"

    # hidden sheet with adjustments
    adj = wb.create_sheet("Adjustments")
    adj["B2"] = "EBITDA adjustments (synthetic)"
    adj["C3"] = 12.5
    adj.sheet_state = "hidden"

    # planted errors
    IS["F3"] = 1400                      # hardcoded revenue FY27E inside forecast formulas
    IS["G5"] = "=G4*Assumptions!$C$5"  # inconsistent D&A formula: uses EBITDA instead of revenue
    rt["C8"] = "MOIC incl. fees"; rt["D8"] = "=C7/(C3-C3)"   # #DIV/0!
    BS["E4"] = "='Old BS'!E4"            # missing sheet
    BS["G6"] = "=G3+G5"  # total assets skips receivables -> balance sheet off by receivables
    IS["H10"] = "=H8-H9+#REF!"           # broken reference
    ds.row_dimensions[7].hidden = True   # hidden row
    rt["C9"] = "=[1]Comps!B4"            # external link
    BS.column_dimensions["D"].hidden = True
    wb.save(os.path.join(HERE, "lbo_with_errors.xlsx"))


def make_dcf():
    wb = Workbook()
    wb.properties.creator = "deal-model-audit synthetic example generator"
    a = wb.active
    a.title = "Assumptions"
    a["B1"] = "DCF assumptions (synthetic)"; a["B1"].font = BOLD
    for i, (l, v) in enumerate([("WACC", 0.11), ("Terminal growth", 0.03), ("Tax rate", 0.25), ("Exit multiple", 9)], start=3):
        a[f"B{i}"] = l; a[f"C{i}"] = v; a[f"C{i}"].font = BLUE

    ws = wb.create_sheet("DCF")
    cols = "CDEFG"
    ws["B1"] = "DCF valuation"; ws["B1"].font = BOLD
    for col, y in zip(cols, ["FY26E", "FY27E", "FY28E", "FY29E", "FY30E"]):
        ws[f"{col}2"] = y; ws[f"{col}2"].font = BOLD
    for r, l in {3: "Revenue", 4: "EBIT", 5: "Tax", 6: "NOPAT", 7: "D&A", 8: "Capex",
                 9: "Change in NWC", 10: "Unlevered FCF", 11: "Discount factor", 12: "PV of FCF"}.items():
        ws[f"B{r}"] = l
    ws["C3"] = 500; ws["C3"].font = BLUE
    for i, col in enumerate(cols):
        if i:
            ws[f"{col}3"] = f"={cols[i-1]}3*1.07"
        ws[f"{col}4"] = f"={col}3*0.22"
        ws[f"{col}5"] = f"={col}4*Assumptions!$C$5"
        ws[f"{col}6"] = f"={col}4-{col}5"
        ws[f"{col}7"] = f"={col}3*0.04"
        ws[f"{col}8"] = f"=-{col}3*0.05"
        ws[f"{col}9"] = f"=-{col}3*0.01"
        ws[f"{col}10"] = f"=SUM({col}6:{col}9)"
        ws[f"{col}11"] = "=1/(1+Assumptions!$C$3)" if i == 0 else f"={cols[i-1]}11/(1+Assumptions!$C$3)"
        ws[f"{col}12"] = f"={col}10*{col}11"
    ws["B14"] = "Sum of PV"; ws["C14"] = "=SUM(C12:G12)"
    ws["B15"] = "Terminal value"; ws["C15"] = "=G10*(1+Assumptions!$C$4)/(Assumptions!$C$3-Assumptions!$C$4)"
    ws["B16"] = "PV of terminal value"; ws["C16"] = "=C15*G11"
    ws["B17"] = "Enterprise value"; ws["C17"] = "=C14+C16"
    ws["B18"] = "Net debt"; ws["C18"] = 150; ws["C18"].font = BLUE
    ws["B19"] = "Equity value"; ws["C19"] = "=C17-C18"
    ws.column_dimensions["B"].width = 22

    # planted errors
    ws["E3"] = 585                       # hardcoded revenue FY28E
    ws["F6"] = "=F4+F5"                  # NOPAT adds tax instead of subtracting
    ws["D8"] = "=#REF!*0.05"             # broken ref
    ws["F11"] = "=E11"  # inconsistent discount factor: FY29E reuses FY28E's factor
    ws["C19"] = "=C17-C18+C19*0"         # self-reference -> circular
    ws["C15"] = "=G10*(1+Assumptions!$C$4)/('WACC Build'!C3-Assumptions!$C$4)"  # missing sheet
    sup = wb.create_sheet("Support")
    sup["B2"] = "Trading comps (synthetic)"
    sup.sheet_state = "veryHidden"
    a["C8"] = "=[Budget.xlsx]Plan!C3"
    wb.save(os.path.join(HERE, "dcf_with_errors.xlsx"))


if __name__ == "__main__":
    make_clean()
    make_lbo()
    make_dcf()
    print("wrote clean_model.xlsx, lbo_with_errors.xlsx, dcf_with_errors.xlsx")
