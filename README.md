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

It reads the formulas (not just the displayed values) with [openpyxl](https://openpyxl.readthedocs.io/), runs 11 deterministic checks, and writes a Markdown and HTML report with the cell address and a severity for every finding. No AI, no upload: the file never leaves your machine.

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

## Checks

| Check | Severity | What it flags | Example finding |
| --- | --- | --- | --- |
| `broken_formula` | critical / high | `#REF!` inside a formula (critical), or a cell showing `#DIV/0!`, `#VALUE!`, `#NAME?`, `#N/A` and other errors. Errors that only propagate from an upstream error are not repeated. | `IS!H10` Formula contains #REF! |
| `broken_sheet_ref` | critical | A formula pointing at a sheet that doesn't exist (deleted or renamed). | `BS!E4` Formula references missing sheet 'Old BS' |
| `balance_sheet_imbalance` | critical | "Total assets" not equal to "Total liabilities + equity" in the same column, or a "Balance sheet check" row that isn't zero. | `BS!G10` Balance sheet off by 186.411 |
| `hardcoded_in_formula_row` | high | A typed-in number sitting between formulas in the same row, e.g. a forecast year pasted as a value. Actuals followed by forecasts are not flagged. | `IS!F3` Hardcoded 1400 'Revenue' between formulas in the same row |
| `inconsistent_row_formula` | high | A formula that breaks the pattern of the other formulas in its row (compared in relative, R1C1-style form). The first and last formula in a row are skipped because they often differ on purpose. | `IS!G5` Formula differs from the other 5 formulas in its row |
| `inconsistent_column_formula` | medium | Same idea down a column. | |
| `circular_reference` | medium | Cells that depend on themselves, directly or through a chain across sheets. One finding per loop. | `DCF!C19` Circular reference: 1 cell(s) |
| `hidden_sheet` | medium / high | Hidden sheets (medium) and very hidden sheets (high). | `Adjustments` Sheet 'Adjustments' is hidden |
| `external_link` | medium | Formulas or workbook records that link to other workbooks. | `Returns!C9` Formula links to another workbook |
| `hidden_rows_cols` | low | Hidden rows or columns. | `Debt!7:7` Hidden rows: 7 |
| `magic_number` | low | Numeric constants typed inside formulas (growth rates, margins) instead of referenced from an assumptions cell. 0, 1, 2, 4, 12, 100, 365 and years are ignored. | `DCF!C4` Formula contains hardcoded constant 0.22 |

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
- [teams-deal-agent-starter](https://github.com/itsearakula/teams-deal-agent-starter): Starter kit for a Microsoft Teams deal agent on open models, with progress updates and approval cards (in progress).
