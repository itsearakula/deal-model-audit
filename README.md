# deal-model-audit

[![CI](https://github.com/itsearakula/deal-model-audit/actions/workflows/ci.yml/badge.svg)](https://github.com/itsearakula/deal-model-audit/actions/workflows/ci.yml)
[![License: MIT](https://img.shields.io/github/license/itsearakula/deal-model-audit)](LICENSE)
[![Python 3.10+](https://img.shields.io/badge/python-3.10%2B-blue.svg)](https://www.python.org/)
[![GitHub stars](https://img.shields.io/github/stars/itsearakula/deal-model-audit?style=flat)](https://github.com/itsearakula/deal-model-audit/stargazers)

One command to find the hardcoded cells, broken formulas and balance sheets that don't balance in an Excel deal, valuation or LBO model.

```bash
deal-model-audit model.xlsx
```

![deal-model-audit demo](assets/demo.gif)

It reads the formulas (not just the displayed values) with [openpyxl](https://openpyxl.readthedocs.io/), runs 12 deterministic checks, and writes a Markdown and HTML report with the cell address and a severity for every finding. No AI, no upload: the file never leaves your machine.

## Quickstart

```bash
pip install git+https://github.com/itsearakula/deal-model-audit
deal-model-audit model.xlsx
```

This writes `model-audit/model-audit.md` and `model-audit/model-audit.html` next to the workbook.

Try it on the synthetic samples:

```bash
git clone https://github.com/itsearakula/deal-model-audit && cd deal-model-audit
pip install -e .
deal-model-audit examples/lbo_with_errors.xlsx
```

Useful options:

| Option | What it does |
| --- | --- |
| `-f md,html,json` | Choose report formats (default `md,html`) |
| `-o DIR` | Where to write reports |
| `--json` | Print JSON to stdout |
| `--no-files` | Print findings only |
| `--min-severity high` | Hide findings below a severity |
| `--disable magic_number,hidden_rows_cols` | Skip checks |
| `--fail-on critical` | Exit 1 if anything critical is found (for CI on model repos) |
| `--list-checks` | List the checks |

Exit codes: `0` ok, `1` `--fail-on` threshold hit, `2` bad input.

Python API:

```python
from deal_model_audit import audit

result = audit("model.xlsx")
for f in result.findings:
    print(f.severity, f.location, f.message)
```

## Browser demo

**[Open the browser demo](https://itsearakula.github.io/deal-model-audit/)**: drop in an `.xlsx` and get the same report as the CLI.

The demo runs the same Python package in your browser through [Pyodide](https://pyodide.org/) (Python compiled to WebAssembly) with openpyxl. **Your file never leaves the browser**: it is read by the page and audited locally, and nothing is uploaded. The page itself downloads the Pyodide runtime, openpyxl and the audit code from GitHub Pages, the jsDelivr CDN and PyPI; those downloads carry none of your data. The first load is about 10 MB and is cached afterwards. Sample buttons include the synthetic examples and the public templates below.

The site lives in [`docs/`](docs) and is served by GitHub Pages from `main:/docs`. After changing the package or samples, run [`docs/build_site.sh`](docs/build_site.sh) to refresh the copies in `docs/pkg` and `docs/samples`.

## Checks

| Check | Severity | What it flags | Example finding |
| --- | --- | --- | --- |
| `broken_formula` | critical / high | `#REF!` inside a formula (critical), or a cell showing `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A` and other errors. Errors that only propagate from an upstream error are not repeated. | `IS!H10` Formula contains #REF! |
| `broken_sheet_ref` | critical | A formula pointing at a sheet that doesn't exist (deleted or renamed). | `BS!E4` Formula references missing sheet 'Old BS' |
| `balance_sheet_imbalance` | critical | "Total assets" not equal to "Total liabilities + equity" in the same column, or a "Balance sheet check" row that isn't zero. | `BS!G10` Balance sheet off by 186.411 |
| `hardcoded_in_formula_row` | high | A typed-in number sitting between formulas in the same row, e.g. a forecast year pasted as a value. Actuals followed by forecasts are not flagged. Downgraded to low if the cell has blue input font or sits in a column headed as an input, assumption, driver, YTM, yield, coupon or spread. | `IS!F3` Hardcoded 1400 'Revenue' between formulas in the same row |
| `inconsistent_row_formula` | high | A formula that breaks the pattern of the other formulas in its row (compared in relative, R1C1-style form). The first and last formula in a row are skipped because they often differ on purpose, and so is the first formula after a blank spacer column (e.g. the first forecast year). A reference written with its own sheet name (`Models!E5` on sheet `Models`) counts as the same as `E5`. | `IS!G5` Formula differs from the other 5 formulas in its row |
| `inconsistent_column_formula` | medium | Same idea down a column. A `SUM` total of the block directly above it is not flagged. | |
| `circular_reference` | medium | Cells that depend on themselves, directly or through a chain across sheets. One finding per loop. | `DCF!C19` Circular reference: 1 cell(s) |
| `hidden_sheet` | medium / high | Hidden sheets (medium) and very hidden sheets (high). | `Adjustments` Sheet 'Adjustments' is hidden |
| `external_link` | medium | Formulas or workbook records that link to other workbooks. | `Returns!C9` Formula links to another workbook |
| `hidden_rows_cols` | low | Hidden rows or columns. | `Debt!7:7` Hidden rows: 7 |
| `magic_number` | low | Numeric constants typed inside formulas (growth rates, margins) instead of referenced from an assumptions cell. 0, 1, 2, 4, 12, 100, 365 and years are ignored. | `DCF!C4` Formula contains hardcoded constant 0.22 |
| `broken_defined_name` | high | Defined names (named ranges), workbook- or sheet-scoped, whose reference is `#REF!`. | `defined name DCF_analysis_test` Defined name 'DCF_analysis_test' refers to #REF! |

## Sample report

From the synthetic LBO model (`examples/lbo_with_errors.xlsx`):

```text
CRITICAL BS!E4                        Formula references missing sheet 'Old BS'
CRITICAL BS!G10                       Balance sheet off by 186.411: total assets 815.2759 vs total liabilities + equity 1,001.6869
CRITICAL IS!H10                       Formula contains #REF!
HIGH     BS!E4                        Formula differs from the other 4 formulas in its row
HIGH     BS!G6                        Formula differs from the other 5 formulas in its row
HIGH     IS!F3                        Hardcoded 1400 'Revenue' between formulas in the same row
HIGH     IS!G5                        Formula differs from the other 5 formulas in its row
HIGH     Returns!D8                   Formula evaluates to #DIV/0! (cached value)
MEDIUM   Adjustments                  Sheet 'Adjustments' is hidden (2 non-empty cells)
MEDIUM   Returns!C9                   Formula links to another workbook
LOW      BS!D:D                       Hidden columns: D
LOW      Debt!7:7                     Hidden rows: 7

lbo_with_errors.xlsx: 12 findings (3 critical, 5 high, 2 medium, 2 low)
```

Full reports for all three samples are committed in [`examples/reports/`](examples/reports): [LBO HTML](examples/reports/lbo_with_errors-audit.html), [LBO Markdown](examples/reports/lbo_with_errors-audit.md), [DCF HTML](examples/reports/dcf_with_errors-audit.html), [clean model](examples/reports/clean_model-audit.md).

## Sample models

All samples are **synthetic**: made-up companies and numbers, generated by [`examples/make_examples.py`](examples/make_examples.py). No client data.

| File | What it is |
| --- | --- |
| [`examples/clean_model.xlsx`](examples/clean_model.xlsx) | A small 3-statement model with no planted errors. Should give 0 findings. |
| [`examples/lbo_with_errors.xlsx`](examples/lbo_with_errors.xlsx) | An LBO (income statement, balance sheet, debt schedule, returns) with 11 planted errors. |
| [`examples/dcf_with_errors.xlsx`](examples/dcf_with_errors.xlsx) | A DCF with 9 planted errors and hardcoded ratios inside formulas. |

The answer key is [`examples/answer_key.json`](examples/answer_key.json). Planted errors in the LBO:

| Location | Planted error |
| --- | --- |
| `IS!F3` | Revenue FY27E typed as 1400 over the growth formula |
| `IS!G5` | D&A FY28E uses EBITDA instead of revenue |
| `IS!H10` | Net income FY29E contains `#REF!` |
| `BS!E4` | Receivables FY26E points at deleted sheet 'Old BS' |
| `BS!G6` | Total assets FY28E skips receivables |
| `BS!G10` | Balance sheet FY28E off by the receivables amount |
| `Returns!D8` | MOIC incl. fees divides by zero |
| `Returns!C9` | Formula links to another workbook |
| `Adjustments` | Hidden sheet |
| `Debt!7:7` | Hidden row 7 (cash sweep %) |
| `BS!D:D` | Hidden column D (FY25A) |

## Accuracy on the planted-error set

`python examples/score.py` compares the findings with the answer key:

| Model | Planted | Found | Missed | False positives | Low magic numbers |
| --- | --- | --- | --- | --- | --- |
| clean_model.xlsx | 0 | 0 | 0 | 0 | 0 |
| lbo_with_errors.xlsx | 11 | 11 | 0 | 1 | 0 |
| dcf_with_errors.xlsx | 9 | 9 | 0 | 0 | 22 |

**Precision 0.95, recall 1.00** on 20 planted errors. The one false positive is `BS!E4`, which is already flagged as a missing-sheet reference and is also flagged as breaking its row's pattern. The 22 low magic-number findings in the DCF are real hardcoded ratios (1.07 growth, 0.22 margin), counted separately because they are a style issue, not a planted error.

This is a tiny, self-made test set. Treat the numbers as a regression check, not as proof of accuracy on real models.

## Accuracy on public templates

The planted-error set above is self-made. To see how the checks behave on models written by other people, three publicly downloadable templates are committed in [`tests/fixtures/public_templates/`](tests/fixtures/public_templates). All three come from GitHub repositories licensed under the **MIT License**, which allows redistribution; the licence pages, licence text, source commits and checksums are recorded in [`tests/fixtures/THIRD_PARTY.md`](tests/fixtures/THIRD_PARTY.md). `tests/test_public_templates.py` pins the findings on each file.

Findings were reviewed by hand against the formulas. Only findings at medium severity or higher are counted below; low findings (magic numbers, and hardcoded numbers downgraded to low) are listed separately. "Before" is the first run on 25 Dec 2026; "after" is after the false-positive fixes described below.

| Template | Licence | Before: findings medium+ | Before: false positives | After: findings medium+ | After: false positives | After: low findings |
| --- | --- | ---: | ---: | ---: | ---: | ---: |
| [catherman/Financial-Model-Analysis](https://github.com/catherman/Financial-Model-Analysis): P&G three-statement model with DCF, WACC and beta sheets | MIT | 57 | 30 | 28 | 0 | 18 |
| [abdullahsxd LBO template](https://github.com/abdullahsxd/financial-modelling-templates/blob/main/LBO/LBO_Model__Formatted.xlsx) | MIT | 0 | 0 | 0 | 0 | 13 |
| [abdullahsxd three-statement + DCF template](https://github.com/abdullahsxd/financial-modelling-templates/blob/main/Three-Statement-Financial-Model/Three-Statement-Financial-Model_Formatted.xlsx) | MIT | 1 | 1 | 0 | 0 | 7 |
| **Total** | | **58** | **31** | **28** | **0** | **38** |

| Test set | Precision before | False-positive rate before | Precision after | False-positive rate after |
| --- | ---: | ---: | ---: | ---: |
| Public templates (3 files, medium+ findings) | 0.47 (27 of 58 correct) | **53%** (31 of 58) | 1.00 (28 of 28 correct) | **0%** (0 of 28) |
| Synthetic planted-error set (3 files, `examples/score.py`) | 0.95 | 5% (1 of 21) | 0.95 | 5% (1 of 21) |

The synthetic set did not show the problem: its precision stayed 0.95 while the public templates started at 0.47. Three public templates is a small sample, and the fixes were designed against the false positives found in these same files, so 0% afterwards is not evidence that the checks are precise on other real models.

**What was wrong, and what changed (25 Dec 2026):**

- **First forecast column after a blank spacer (24 false positives, P&G model).** Column H is the first forecast year and sits after a blank spacer column G, so its formulas look back to column F (`=F13+...`) or average the historical years (`=AVERAGE(D44:F44)`), while later years copy the prior year. The first formula after a blank spacer column or row is now skipped, like the first and last formula in a line. Cost: a real error in that first column after a spacer is now missed by this check.
- **SUM total rows (3 false positives, P&G model).** `MV Debt and Weighted YTM (Rd)!H35`, `I35` and `K35` are `SUM` totals of the block above them, flagged as inconsistent columns. A `SUM`/`SUBTOTAL` of the block directly above (or to the left) is no longer flagged.
- **Sheet-name prefix (1 false positive, abdullahsxd three-statement template).** `Models!E4` is `=D4*(1+Models!E5)`, the same as its neighbours except that the reference carries the sheet's own name. A prefix naming the cell's own sheet is now ignored when comparing patterns.
- **Typed yield inputs (3 false positives, P&G model).** `MV Debt and Weighted YTM (Rd)!J33`, `J39` and `J40` are YTM inputs typed into a column of yield formulas. They are still reported, but downgraded from high to low because their column is headed "YTM (%)". Cells with blue input font are downgraded the same way. They are not counted in the medium+ table above.
- **Missed `#REF!` defined name (P&G model).** The defined name `DCF_analysis_test` is `#REF!`. A new `broken_defined_name` check reports it (high). This is the extra correct finding after the fixes (27 before, 28 after).

**Still true after the fixes (P&G model):** 24 `#VALUE!` results in `Beta computation!O307:P318`, which subtract a blank cell from a `" "` text placeholder left by an `IF` outside the chosen date window; and 3 circular-reference loops, one per forecast year, around the balance-sheet cash/debt plug (`BAL Hist Forecast!H13`, `I13`, `J13`, 9 cells each). The loops are real; whether they are intended depends on iterative calculation being on.

**Still not checked:** the P&G balance sheet totals are labelled "Liabilities and Equity" and there is no "Total assets" label, so the balance-sheet check does not recognise it. The cash-flow check row "Checks to Balance sheet?" reads YES. The abdullahsxd LBO template has 13 low magic-number findings only. The abdullahsxd three-statement template's balance sheet balances (its Checks tab shows 0).

## Limits

- **It flags risks, it doesn't judge assumptions.** A hardcoded number can be deliberate, and a circular reference can be intentional (interest on average debt with iterative calculation).
- The balance-sheet check compares saved calculated values. openpyxl can't calculate formulas, so a file written by a library and never opened in Excel or LibreOffice has no saved values; the tool then reports an info note instead. Re-save the file in Excel to enable it.
- `#DIV/0!` and similar errors are detected from saved values too, and from error codes typed into formulas.
- Hardcoded-number detection looks across rows only. Vertical stacks often mix inputs and calculations, which caused false positives.
- Circular-reference detection follows A1 references. It doesn't follow `INDIRECT`, `OFFSET` or named ranges.
- Balance-sheet detection relies on labels such as "Total assets" and "Total liabilities + equity". Unusual labels are missed.
- `.xlsx` and `.xlsm` only. No `.xls`, `.xlsb` or Google Sheets.

## Roadmap

- Follow named ranges, `INDIRECT` and `OFFSET` in the circular-reference check
- Cross-sheet consistency (e.g. a cash flow statement that doesn't tie to the balance sheet)
- Compare two versions of a model and list changed formulas
- Optional LLM explanation layer: plain-English notes on each finding. Not built; the checks themselves will stay deterministic.

## Development

```bash
pip install -e ".[dev]"
pytest --cov=deal_model_audit
python examples/make_examples.py   # regenerate samples (then recalculate in LibreOffice, see the script)
python3 assets/make_demo_gif.py    # rebuild the demo GIF (needs Pillow and Chrome)
```

CI runs the tests on Python 3.10 to 3.13.

## License

MIT

## Related repos

Private, auditable AI agents for finance and deal teams, by [Srinal Earakula](https://github.com/itsearakula).

**Safety rails**

- [agent-pay-guard](https://github.com/itsearakula/agent-pay-guard): Spend caps, approval holds, idempotency ledger and signed receipts for AI agents that move money.
- [dealroom-injection-bench](https://github.com/itsearakula/dealroom-injection-bench): Benchmark of whether AI models follow harmless hidden instructions planted in synthetic deal documents.
- [private-llm-gateway](https://github.com/itsearakula/private-llm-gateway): OpenAI-compatible proxy for private or client-owned models, with PII redaction, audit log, caps and approval hooks.

**Diligence**

- [deal-model-audit](https://github.com/itsearakula/deal-model-audit) (this repo): One-command audit of Excel deal models: hardcoded cells, broken formulas, circular refs and balance sheets that don't balance.
- [dataroom-redflags](https://github.com/itsearakula/dataroom-redflags): Local open-model diligence agent that writes a red-flag memo with every flag cited to a source page.
- [india-dataroom-parser](https://github.com/itsearakula/india-dataroom-parser): Turns Indian deal-room files (GST, ITR, MCA, Tally, bank statements) into cited JSON/CSV with cross-checks.

**Infra**

- [box-sizer](https://github.com/itsearakula/box-sizer): Estimates how many finance users one DGX Spark, Mac Studio or rented GPU can serve, and the cost per seat.
- [teams-deal-agent-starter](https://github.com/itsearakula/teams-deal-agent-starter): Starter kit for a Microsoft Teams deal agent on open models, with progress updates and approval cards.
