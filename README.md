# Drax Group plc (DRX LN): initiation of coverage

[![CI](https://github.com/Jamescoding-cav/drax-initiation-of-coverage/actions/workflows/ci.yml/badge.svg)](https://github.com/Jamescoding-cav/drax-initiation-of-coverage/actions/workflows/ci.yml)

An equity research initiation on Drax Group plc, the UK power generator moving from biomass towards flexible generation, solar and wind. The Excel model is generated from Python (`model/build_model.py`) so that every number is a formula traceable to a sourced input, and every change is tested in CI before it is merged.

> Independent student work by James Cavan. Not investment advice. Figures use public information up to 14 December 2026.

## Current status

**Iteration 2 of 9.** CI builds the workbook, recalculates it in LibreOffice and runs pytest on every push and pull request. Download the latest workbook from the newest run on the Actions tab. The workbook is still empty. Next: the Assumptions sheet (issue #3).

## Repository layout

| Path | What it is |
| --- | --- |
| `model/build_model.py` | Builds `Drax_Initiation_Model.xlsx` with live formulas (inputs in blue, formulas in black, sheet links in green) |
| `scripts/recalc.py` | Recalculates the workbook in headless LibreOffice so tests can read formula results |
| `tests/` | pytest checks: no formula errors, historic figures tie to reported numbers, balance sheet balances, valuation logic |
| `.github/workflows/ci.yml` | Runs the build and tests on every push and pull request |

## How to run

```bash
pip install -r requirements.txt
python model/build_model.py            # writes output/Drax_Initiation_Model.xlsx
pytest -v                              # needs LibreOffice (soffice) on PATH
```

## Iteration log

Newest first. Each iteration is one branch and one pull request, merged only once CI passes.

### Iteration 2: CI pipeline (PR #11)

- **Changed:** added a pytest fixture that builds and recalculates the workbook, a smoke test, and a GitHub Actions workflow. Every run uploads the workbook as an artifact.
- **Problem found:** the first CI run failed with `FileNotFoundError: 'soffice'` because GitHub's Ubuntu runner has no LibreOffice. Fixed by installing `libreoffice-calc` in the workflow.
- **Result:** CI is green. From here on, nothing merges unless the build and tests pass.

### Iteration 1: Python environment and recalculation helper (PR #10)

- **Changed:** added `requirements.txt` (openpyxl, pytest), a `model/build_model.py` skeleton that saves an empty workbook, and `scripts/recalc.py`.
- **Why:** the model is generated in code, so every formula can be reviewed in a diff. openpyxl writes formulas without results, so tests need LibreOffice to calculate them first.
- **Result:** `python model/build_model.py` writes `output/Drax_Initiation_Model.xlsx` (one empty sheet).

## Licence

Code: MIT (see `LICENSE`). Research note text and conclusions © James Cavan.
