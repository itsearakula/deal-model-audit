import json
import os
import subprocess
import sys

import pytest

from deal_model_audit import audit
from deal_model_audit.cli import main
from conftest import EXAMPLES, ROOT, checks_at, make_wb

sys.path.insert(0, EXAMPLES)
from score import score  # noqa: E402


def key():
    return json.load(open(os.path.join(EXAMPLES, "answer_key.json")))


def test_clean_model_has_no_findings():
    assert audit(os.path.join(EXAMPLES, "clean_model.xlsx")).findings == []


@pytest.mark.parametrize("fname", ["lbo_with_errors.xlsx", "dcf_with_errors.xlsx"])
def test_every_planted_error_is_found(fname):
    res = audit(os.path.join(EXAMPLES, fname))
    found = {((f.location or "(workbook)"), f.check) for f in res.findings}
    for p in key()[fname]["planted"]:
        assert (p["location"], p["check"]) in found, p


def test_lbo_specific_messages():
    res = audit(os.path.join(EXAMPLES, "lbo_with_errors.xlsx"))
    msgs = {(f.location, f.check): f.message for f in res.findings}
    assert "Hardcoded 1400" in msgs[("IS!F3", "hardcoded_in_formula_row")]
    assert "off by 186.411" in msgs[("BS!G10", "balance_sheet_imbalance")]
    assert "Adjustments" in msgs[("Adjustments", "hidden_sheet")]
    assert "#DIV/0!" in msgs[("Returns!D8", "broken_formula")]


def test_answer_key_precision_and_recall():
    s = score()
    assert s["recall"] == 1.0
    assert s["precision"] >= 0.9


def test_propagated_errors_not_reported():
    res = audit(os.path.join(EXAMPLES, "lbo_with_errors.xlsx"))
    broken = checks_at(res, "broken_formula")
    assert broken == ["IS!H10", "Returns!D8"]


def test_cli_writes_reports(tmp_path, capsys):
    out = tmp_path / "rep"
    rc = main([os.path.join(EXAMPLES, "lbo_with_errors.xlsx"), "-f", "md,html,json", "-o", str(out)])
    assert rc == 0
    files = sorted(os.listdir(out))
    assert files == ["lbo_with_errors-audit.html", "lbo_with_errors-audit.json", "lbo_with_errors-audit.md"]
    md = (out / "lbo_with_errors-audit.md").read_text()
    assert "IS!F3" in md and "critical" in md
    htm = (out / "lbo_with_errors-audit.html").read_text()
    assert "<table>" in htm and "Balance sheet off by" in htm
    data = json.loads((out / "lbo_with_errors-audit.json").read_text())
    assert data["counts"]["critical"] == 3


def test_cli_default_output_dir_next_to_file(tmp_path):
    import shutil
    src = os.path.join(EXAMPLES, "clean_model.xlsx")
    dst = tmp_path / "clean_model.xlsx"
    shutil.copy(src, dst)
    assert main([str(dst)]) == 0
    assert (tmp_path / "clean_model-audit" / "clean_model-audit.html").exists()


def test_cli_json_stdout(capsys):
    rc = main([os.path.join(EXAMPLES, "dcf_with_errors.xlsx"), "--json", "--no-files"])
    assert rc == 0
    data = json.loads(capsys.readouterr().out)
    assert data["findings"]


def test_cli_fail_on(capsys):
    lbo = os.path.join(EXAMPLES, "lbo_with_errors.xlsx")
    assert main([lbo, "--no-files", "--fail-on", "critical"]) == 1
    assert main([os.path.join(EXAMPLES, "clean_model.xlsx"), "--no-files", "--fail-on", "low"]) == 0


def test_cli_min_severity_and_disable(capsys):
    lbo = os.path.join(EXAMPLES, "lbo_with_errors.xlsx")
    main([lbo, "--no-files", "--json", "--min-severity", "critical"])
    data = json.loads(capsys.readouterr().out)
    assert {f["severity"] for f in data["findings"]} == {"critical"}
    main([lbo, "--no-files", "--json", "--disable", "hidden_sheet,external_link"])
    data = json.loads(capsys.readouterr().out)
    assert not {f["check"] for f in data["findings"]} & {"hidden_sheet", "external_link"}


def test_cli_errors(tmp_path, capsys):
    assert main([str(tmp_path / "missing.xlsx")]) == 2
    bad = tmp_path / "bad.xlsx"
    bad.write_text("not a workbook")
    assert main([str(bad)]) == 2
    assert main([]) == 2
    assert main([os.path.join(EXAMPLES, "clean_model.xlsx"), "--disable", "nope"]) == 2
    assert main([os.path.join(EXAMPLES, "clean_model.xlsx"), "-f", "pdf", "-o", str(tmp_path)]) == 2


def test_cli_list_checks(capsys):
    assert main(["--list-checks"]) == 0
    assert "balance_sheet_imbalance" in capsys.readouterr().out


def test_python_dash_m():
    env = dict(os.environ, PYTHONPATH=os.path.join(ROOT, "src"))
    r = subprocess.run([sys.executable, "-m", "deal_model_audit", "--version"], capture_output=True, text=True, env=env)
    assert r.returncode == 0 and "deal-model-audit" in r.stdout


def test_html_escapes_content(tmp_path):
    from deal_model_audit.report import to_html
    p = make_wb(tmp_path, {"<S>": {"A1": "=B1+#REF!"}})
    h = to_html(audit(p))
    assert "<S>!A1" not in h and "&lt;S&gt;!A1" in h
