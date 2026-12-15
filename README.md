# Drax Group plc (DRX LN): initiation of coverage

[![CI](https://github.com/Jamescoding-cav/drax-initiation-of-coverage/actions/workflows/ci.yml/badge.svg)](https://github.com/Jamescoding-cav/drax-initiation-of-coverage/actions/workflows/ci.yml)

An equity research initiation on Drax Group plc, the UK power generator moving from biomass towards flexible generation, solar and wind. The Excel model is generated from Python (`model/build_model.py`) so that every number is a formula traceable to a sourced input, and every change is tested in CI before it is merged.

> Independent student work by James Cavan. Not investment advice. Figures use public information up to 14 December 2026.

## Current status

**v1.0 released.** Read the [note](note/Drax_Initiation_Note.md) ([PDF](note/Drax_Initiation_Note.pdf)), or download the model from the [latest release](https://github.com/Jamescoding-cav/drax-initiation-of-coverage/releases/latest). 21 tests pass in CI.

Open items before external use: replace the approximate opening equity (#19); refresh the share price, consensus and peer multiples.

## Headline call

**HOLD, target price 875p** (share price 895p on 7 Dec 2026; −2% to target, 4.0% 2027E yield).

- **The transition is real and priced:** non-biomass EBITDA rises from 16% (2025) to 59% (2028E). At peer-style multiples those businesses are worth c.76% of today's EV.
- **2027 is the trough:** EBITDA £660m and EPS 52p (−42%) as the Renewables Obligation ends and interest on the BSIF debt arrives; 17x 2027E P/E.
- **After 2031 is binary:** base case assumes no biomass generation after the CfD ends (875p). A paid role for the site would be worth 1,315p; weaker new businesses 610p.

| | DCF | Sum-of-the-parts | Target | Bear | Bull |
| --- | --- | --- | --- | --- | --- |
| Value per share | 943p | 808p | **875p** | 610p | 1,315p |

## Repository layout

| Path | What it is |
| --- | --- |
| `model/build_model.py` | Builds `Drax_Initiation_Model.xlsx` with live formulas (inputs in blue, formulas in black, sheet links in green) |
| `scripts/recalc.py` | Recalculates the workbook in headless LibreOffice so tests can read formula results |
| `tests/` | pytest checks: no formula errors, historic figures tie to reported numbers, balance sheet balances, valuation logic |
| `.github/workflows/ci.yml` | Runs the build and tests on every push and pull request |
| `note/` | The research note (markdown and PDF) and the EBITDA-mix chart |

## How to run

```bash
pip install -r requirements.txt
python model/build_model.py            # writes output/Drax_Initiation_Model.xlsx
pytest -v                              # needs LibreOffice (soffice) on PATH
```

## Iteration log

Newest first. Each iteration is one branch and one pull request, merged only once CI passes.

### Iteration 9: Research note and v1.0 (PR #22)

- **Changed:** added the initiation note as markdown (`note/Drax_Initiation_Note.md`, renders on GitHub) and as a PDF, plus the EBITDA-mix chart. Tagged `v1.0` and published a release with the PDF and the workbook attached.
- **Result:** first complete version. Every number in the note comes from the tested model.

### Iteration 8: Assumption review (PR #21)

- **Changed:** one assumption per commit, each with its own CI run: Solar & Wind held flat after 2029 (only committed projects); Flexgen 2030–31 trimmed; terminal non-biomass EBITDA cut from £580m to £520m to match 2031E; SOTP moved to 2029E (first full year of the committed portfolio), discounted two years.
- **Test added:** 2029E EBITDA sits inside management's £800–900m CMD range (we forecast £810m, at the bottom).
- **Result:** target **920p → 915p → 910p → 860p → 875p**. The DCF–SOTP gap narrows from 38% to 17%. The rating stays HOLD.

### Iteration 7: Valuation, first pass (PR #20)

- **Changed:** added the Valuation sheet: WACC (8.4%), a 2027–31 DCF with a terminal value on the post-2031 business, a risked data-centre option (£166m), a sum-of-the-parts on 2028E EBITDA, the target price and rating rule, market-implied multiples, bull/base/bear scenarios, a sensitivity grid and a peer table.
- **Tests added:** terminal value under 75% of EV; target price rounded to 5p; rating follows the return rule; bear < base < bull.
- **Result (first pass):** DCF 1065p, SOTP 773p, **target 920p, HOLD** (6.8% total return at 895p). Scenarios: bear 707p, bull 1446p.
- **Concern raised for the next iteration:** the DCF is 38% above the SOTP. The gap comes from Solar & Wind and Flexgen growth after 2029 that isn't backed by committed capex, and the SOTP is measured in 2028, before the batteries are fully online.

### Iteration 6: Summary balance sheet (PR #18)

- **Changed:** added a summary balance sheet (working capital, fixed assets, net debt, equity) rolled forward from end-2025, plus a balance check and return on equity.
- **Test added:** the balance check is zero in every year 2025–2031. It passed first time, because each balance sheet line is driven by the same flows as the cash flow.
- **Known gap:** opening 2025 equity is estimated from price-to-book. Issue #19 is open to replace it with the annual report figure. It doesn't affect EPS, cash flow or valuation.
- **Result:** the three statements are linked and the balance sheet balances.

### Iteration 5: Cash flow and net debt (PR #16)

- **Changed:** added cash flow from EBITDA to free cash flow, then a net debt bridge (BSIF acquisition, dividends, buybacks, other) and leverage ratios. Forecast interest is now charged on opening net debt plus in-year acquisitions, which replaces the zero placeholder from iteration 4.
- **Test added:** historic net debt ties to reported (FY24 £992m, FY25 £784m).
- **Problem found:** the bridge gave £1,026m / £814m. Tax and interest are taken at the P&L charge, not cash paid, and the historic "other" line hadn't absorbed the difference. Recalibrated (issue #17).
- **Result:** net debt peaks at £1.75bn at end-2026E (2.3x reported, 2.1x pro forma with a full year of BSIF) and falls to £0.9bn by 2029E. Forecast EPS now carries real interest cost: 2027E EPS is 52p.

### Iteration 4: Income statement and EPS (PR #14)

- **Changed:** added the Financials sheet with segment EBITDA linked from Assumptions, plus the adjusted P&L down to EPS, DPS and dividend cover. Forecast interest is zero for now, because it needs net debt from the next iteration.
- **Tests added:** group EBITDA and adjusted EPS tie to reported figures.
- **Problem found:** historic EPS came out at 133.7p / 145.8p against 128.4p / 137.7p reported. Drax's reported adjusted operating profit sits £22–33m below EBITDA minus D&A, and FY25 finance costs had the FX gain netted the wrong way. Fixed by deriving "D&A and other" from reported operating profit (issue #15).
- **Result:** historic EPS ties to within 0.3p. Forecast EPS falls from 89p (2026E) to 52p (2027E) when the Renewables Obligation ends.

### Iteration 3: Assumptions sheet (PR #12)

- **Changed:** added the Cover sheet, segment EBITDA inputs (2024A–2025A reported, 2026E–2031E forecast), P&L and cash-flow drivers, valuation inputs and a Sources sheet. Every hardcoded number has a note with its source.
- **Tests added:** segment EBITDA ties to reported group EBITDA (FY24 £1,064m, FY25 £947m); no formula errors anywhere in the workbook.
- **Problem found:** the formula-error test failed on `Assumptions!K61 = #VALUE!`. A note starting with "=" had been saved as a formula. Fixed by rewording it (issue #13).
- **Result:** 3 tests pass. The inputs are complete, but nothing is calculated from them yet.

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
