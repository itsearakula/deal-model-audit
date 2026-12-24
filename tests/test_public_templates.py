"""Regression tests on publicly licensed third-party model templates.

The templates and their licences are documented in tests/fixtures/THIRD_PARTY.md.
The expected findings are a snapshot of what the audit reports after the false-positive
fixes of 25 Dec 2026. If a check changes, these tests show which findings on real
templates moved.
"""
import hashlib
import json
import os

import pytest

from deal_model_audit import audit

FIX = os.path.join(os.path.dirname(os.path.abspath(__file__)), "fixtures", "public_templates")
EXPECTED = json.load(open(os.path.join(FIX, "expected_findings.json")))

SHA256 = {
    "catherman_pg_three_statement_dcf.xlsx": "98e26f56b258444d2ac06830f769174dc93f443268c570392a68cd66ba06eb34",
    "abdullahsxd_lbo_model.xlsx": "d73b6685280faf1a5ed782ed4cefff5a256e03ffb327fb31fd605d36b7051d11",
    "abdullahsxd_three_statement_dcf.xlsx": "7e809ee0f8426fbfdd167bf949a81dcdf36b7ad42c3e523060416ecd6b764298",
}


def _locs(name, check, include_low=True):
    r = audit(os.path.join(FIX, name))
    return sorted(f.location for f in r.findings if f.check == check and (include_low or f.severity != "low"))


@pytest.mark.parametrize("name", sorted(SHA256))
def test_fixture_is_unmodified_copy(name):
    with open(os.path.join(FIX, name), "rb") as fh:
        assert hashlib.sha256(fh.read()).hexdigest() == SHA256[name]


def test_licence_copies_present():
    lic_dir = os.path.join(FIX, "licenses")
    texts = [open(os.path.join(lic_dir, f)).read() for f in os.listdir(lic_dir)]
    assert len(texts) == 2
    for t in texts:
        assert t.startswith("MIT License")
        assert "to use, copy, modify, merge, publish, distribute, sublicense, and/or sell" in t


@pytest.mark.parametrize("name", sorted(SHA256))
def test_findings_match_snapshot(name):
    r = audit(os.path.join(FIX, name))
    found = sorted([f.check, f.severity, f.location] for f in r.findings)
    assert found == sorted(EXPECTED[name]["findings"])
    assert r.counts == EXPECTED[name]["counts"]


def test_catherman_beta_value_errors_are_reported():
    # O/P 307-318 subtract a blank cell from a text " " placeholder: real #VALUE! errors.
    locs = _locs("catherman_pg_three_statement_dcf.xlsx", "broken_formula")
    assert set(locs) == {f"Beta computation!{c}{r}" for c in "OP" for r in range(307, 319)}


def test_catherman_cash_plug_circularity_is_reported():
    assert _locs("catherman_pg_three_statement_dcf.xlsx", "circular_reference") == [
        "BAL Hist Forecast!H13", "BAL Hist Forecast!I13", "BAL Hist Forecast!J13"]


def test_catherman_ref_defined_name_is_reported():
    assert _locs("catherman_pg_three_statement_dcf.xlsx", "broken_defined_name") == [
        "defined name DCF_analysis_test"]


def test_catherman_first_forecast_column_after_spacer_not_flagged():
    # Column H is the first forecast year, after a blank spacer column G.
    assert _locs("catherman_pg_three_statement_dcf.xlsx", "inconsistent_row_formula") == []


def test_catherman_sum_total_rows_not_flagged():
    assert _locs("catherman_pg_three_statement_dcf.xlsx", "inconsistent_column_formula") == []


def test_catherman_typed_ytm_inputs_downgraded_to_low():
    r = audit(os.path.join(FIX, "catherman_pg_three_statement_dcf.xlsx"))
    got = sorted((f.location, f.severity) for f in r.findings if f.check == "hardcoded_in_formula_row")
    assert got == [
        ("MV Debt and Weighted YTM (Rd)!J33", "low"),
        ("MV Debt and Weighted YTM (Rd)!J39", "low"),
        ("MV Debt and Weighted YTM (Rd)!J40", "low"),
    ]


def test_abdullahsxd_lbo_has_only_low_magic_numbers():
    r = audit(os.path.join(FIX, "abdullahsxd_lbo_model.xlsx"))
    assert {f.check for f in r.findings} == {"magic_number"}
    assert len(r.findings) == 13


def test_abdullahsxd_three_statement_sheet_prefix_not_flagged():
    # Models!E4 is =D4*(1+Models!E5): same as its neighbours, only the sheet name is added.
    r = audit(os.path.join(FIX, "abdullahsxd_three_statement_dcf.xlsx"))
    assert [f for f in r.findings if f.severity != "low"] == []
    assert r.counts["critical"] == 0
