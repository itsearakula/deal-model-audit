#!/usr/bin/env bash
# Refresh the GitHub Pages site in docs/: copy the Python package and the sample
# workbooks next to docs/index.html, so the browser demo runs the same code as the CLI.
# Pages serves main:/docs directly.
set -euo pipefail
cd "$(dirname "$0")/.."
out="docs"
rm -rf "$out/pkg" "$out/samples"
mkdir -p "$out/pkg/deal_model_audit/checks" "$out/samples"
touch "$out/.nojekyll"
for f in __init__.py audit.py findings.py formulas.py report.py workbook.py; do
  cp "src/deal_model_audit/$f" "$out/pkg/deal_model_audit/$f"
done
cp src/deal_model_audit/checks/__init__.py src/deal_model_audit/checks/all_checks.py "$out/pkg/deal_model_audit/checks/"
cp examples/lbo_with_errors.xlsx examples/dcf_with_errors.xlsx examples/clean_model.xlsx "$out/samples/"
cp tests/fixtures/public_templates/*.xlsx "$out/samples/"
echo "site refreshed in $out"
