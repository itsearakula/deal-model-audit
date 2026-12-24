"""The GitHub Pages demo in docs/ must ship the same package and samples as the repo."""
import filecmp
import os

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PKG = ["__init__.py", "audit.py", "findings.py", "formulas.py", "report.py", "workbook.py",
       "checks/__init__.py", "checks/all_checks.py"]


def test_docs_pkg_matches_src():
    for f in PKG:
        a = os.path.join(ROOT, "src", "deal_model_audit", f)
        b = os.path.join(ROOT, "docs", "pkg", "deal_model_audit", f)
        assert os.path.exists(b), f"{b} missing; run docs/build_site.sh"
        assert filecmp.cmp(a, b, shallow=False), f"docs/pkg/{f} is stale; run docs/build_site.sh"


def test_docs_samples_match():
    pairs = [(os.path.join("examples", f), f) for f in ("lbo_with_errors.xlsx", "dcf_with_errors.xlsx", "clean_model.xlsx")]
    fx = os.path.join(ROOT, "tests", "fixtures", "public_templates")
    pairs += [(os.path.join("tests", "fixtures", "public_templates", f), f) for f in os.listdir(fx) if f.endswith(".xlsx")]
    for src, name in pairs:
        b = os.path.join(ROOT, "docs", "samples", name)
        assert os.path.exists(b), f"{b} missing; run docs/build_site.sh"
        assert filecmp.cmp(os.path.join(ROOT, src), b, shallow=False)


def test_docs_page_says_files_stay_in_browser():
    html = open(os.path.join(ROOT, "docs", "index.html")).read()
    assert "never leaves your browser" in html
    assert "pyodide" in html.lower()
