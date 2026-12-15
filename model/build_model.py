"""Build the Drax Group initiation-of-coverage model as an Excel workbook.

Usage: python model/build_model.py [output_dir]
"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.comments import Comment
import json
import sys
from pathlib import Path

OUT_DIR = Path(sys.argv[1]) if len(sys.argv) > 1 else Path(__file__).resolve().parent.parent / "output"
OUT_DIR.mkdir(parents=True, exist_ok=True)


wb = Workbook()

F = "Arial"
BLUE = Font(name=F, color="0000FF", size=10)
BLACK = Font(name=F, color="000000", size=10)
GREEN = Font(name=F, color="008000", size=10)
BOLD = Font(name=F, bold=True, size=10)
HDR = Font(name=F, bold=True, size=10, color="FFFFFF")
TITLE = Font(name=F, bold=True, size=14)
NOTE = Font(name=F, italic=True, size=9, color="555555")
HFILL = PatternFill("solid", fgColor="1F3864")
YFILL = PatternFill("solid", fgColor="FFFF00")
SFILL = PatternFill("solid", fgColor="D9E1F2")
thin = Side(style="thin", color="999999")
TOP = Border(top=thin)

NUM = '#,##0;(#,##0);"-"'
NUM1 = '#,##0.0;(#,##0.0);"-"'
PCT = '0.0%;(0.0%);"-"'
MULT = '0.0"x"'
PENCE = '#,##0.0"p";(#,##0.0"p");"-"'

YEARS = ["2024A", "2025A", "2026E", "2027E", "2028E", "2029E", "2030E", "2031E"]
COLS = ["C", "D", "E", "F", "G", "H", "I", "J"]
FC = COLS[2:]  # forecast columns


def header(ws, r, title):
    ws[f"A{r}"] = title
    ws[f"A{r}"].font = HDR
    for c in ["A", "B"] + COLS:
        ws[f"{c}{r}"].fill = HFILL
    for c, y in zip(COLS, YEARS):
        ws[f"{c}{r}"] = y
        ws[f"{c}{r}"].font = HDR
        ws[f"{c}{r}"].alignment = Alignment(horizontal="right")


def row(ws, r, label, vals, fmt=NUM, font=None, unit="£m", note=None, bold=False):
    ws[f"A{r}"] = label
    ws[f"A{r}"].font = BOLD if bold else BLACK
    ws[f"B{r}"] = unit
    ws[f"B{r}"].font = NOTE
    for c, v in zip(COLS, vals):
        if v is None:
            continue
        cell = ws[f"{c}{r}"]
        cell.value = v
        cell.number_format = fmt
        if font is not None:
            cell.font = font
        else:
            cell.font = (BLUE if not (isinstance(v, str) and v.startswith("=")) else BLACK)
        if bold:
            cell.font = Font(name=F, bold=True, size=10, color=cell.font.color.rgb if cell.font.color else "000000")
    if note:
        ws[f"K{r}"] = note
        ws[f"K{r}"].font = NOTE


# ---------------------------------------------------------------- Cover
cv = wb.active
cv.title = "Cover"
cv["A1"] = "Drax Group plc (DRX LN) – Initiation of coverage model"
cv["A1"].font = TITLE
lines = [
    "Independent student work by James Cavan. Not investment advice. Prepared 14 December 2026.",
    "",
    "Tabs: Assumptions (all inputs, blue) → Financials (segment EBITDA, P&L, cash flow, net debt, summary balance sheet) → Valuation (WACC, DCF, sum-of-the-parts, scenarios, target price) → Sources.",
    "Colour code: blue = hardcoded input; black = formula; green = link to another sheet; yellow fill = key assumption.",
    "Units: £m unless stated; per-share figures in pence. Financial year to 31 December.",
    "Historic figures (2024A, 2025A) are as reported in Drax's FY2025 preliminary results (26 Feb 2026). Forecasts are the author's.",
    "Segments: forecasts follow the new reporting structure announced at the 23 Nov 2026 CMD (Biomass Operations = Pellet Production + Biomass Generation; Flexgen; Solar & Wind).",
    "Summary balance sheet: the opening 2025 equity figure is an approximation (see Assumptions note). Replace it with the AR25 balance sheet before publishing.",
]
for i, t in enumerate(lines, start=3):
    cv[f"A{i}"] = t
    cv[f"A{i}"].font = Font(name=F, size=10)
cv.column_dimensions["A"].width = 140


# ---------------------------------------------------------------- Assumptions
A = wb.create_sheet("Assumptions")
A.column_dimensions["A"].width = 46
A.column_dimensions["B"].width = 8
for c in COLS:
    A.column_dimensions[c].width = 10
A.column_dimensions["K"].width = 90
A["A1"] = "Assumptions (inputs in blue; historic = reported, forecast = author estimates)"
A["A1"].font = TITLE

header(A, 3, "Segment Adj. EBITDA (£m)")
seg = {
    "Pellet Production": [143, 129, 115, 90, 85, 85, 85, 60],
    "Biomass Generation": [814, 725, 470, 270, 230, 230, 230, 60],
    "Pumped Storage & Hydro": [138, 111, 85, 105, 125, 130, 135, 140],
    "Flexgen other (OCGT, BESS, Energy Solutions, Flexitricity)": [51, 49, 75, 110, 170, 250, 270, 290],
    "Solar & Wind (BSIF from Aug-26)": [0, 0, 60, 140, 155, 175, 190, 210],
    "Other costs & eliminations": [-82, -67, -45, -55, -55, -55, -57, -58],
}
seg_notes = {
    "Pellet Production": "FY25: 129 (FY24 143). H1-26: 64. Lower internal transfer price from 2027; post-Mar-31 third-party sales only.",
    "Biomass Generation": "FY25: 725. H1-26: 159 (H1-25: 332). 2027 = Q1 under RO + 9 months CfD + c.2TWh summer merchant. 2028-30 = CfD (6TWh collar, £109.90/MWh 2012 real) + merchant above collar + system support. 2031 = Q1 only; no support assumed after Mar-31.",
    "Pumped Storage & Hydro": "FY25: 111. H1-26: 47. Cruachan units 3-4 out until 2027 (SPEN grid fault); +40MW refurbishment from 2027.",
    "Flexgen other (OCGT, BESS, Energy Solutions, Flexitricity)": "FY25 Energy Solutions I&C 54 + SME (5). H1-26: ES 27, OCGT 4, Flexitricity (1). 3 OCGTs (c.0.3GW each) + 710MW BESS (FID) commissioning 2027-28.",
    "Solar & Wind (BSIF from Aug-26)": "BSIF FY25 EBITDA c.£130m (Drax H1-26). Consolidated from 1 Aug 2026. +c.130MW CfD solar from 2028 (£120m FID, Oct-26).",
    "Other costs & eliminations": "FY25: eliminations (37) + Innovation, Capital Projects & Other (31). H1-26 Other (21).",
}
r = 4
seg_rows = {}
for k, v in seg.items():
    row(A, r, k, v, note=seg_notes[k])
    for c in FC:
        A[f"{c}{r}"].fill = YFILL
    seg_rows[k] = r
    r += 1
A[f"A{r}"] = "Note: 2024A Flexgen other = I&C 81 + SME (30); Other = eliminations (47) + other (34) (rounded to reported group 1,064)."
A[f"A{r}"].font = NOTE
r += 2


header(A, r, "P&L and cash flow drivers")
r += 1
drv = {}
def drow(key, label, vals, fmt=NUM, unit="£m", note=None, yellow=False):
    global r
    row(A, r, label, vals, fmt=fmt, unit=unit, note=note)
    if yellow:
        for c in FC:
            A[f"{c}{r}"].fill = YFILL
    drv[key] = r
    r += 1

drow("da", "Depreciation, amortisation & other (to adj. operating profit)", [263.8, 275.8, 285, 325, 345, 355, 360, 320],
     note="Historic derived = Adj. EBITDA less reported adj. operating profit (FY25 947-671.2; FY24 1,064-800.2): D&A 243.1 plus c.£33m other. Forecast Adds BSIF (c.£60m pa), OCGT, BESS. Falls in 2031 as biomass assets fully depreciated.")
drow("fin_hist", "Net finance costs incl. FX (historic only)", [96.2, 47.9, None, None, None, None, None, None],
     note="FY25: interest payable 73.9 - receivable 17.8 - FX gain 8.2 = 47.9 (FY24: 106.9-20.1+9.4). Reconciles to adj. PBT 623.3 / 704.0.")
drow("rate", "Interest rate on opening net debt", [None, None, 0.06, 0.06, 0.06, 0.06, 0.06, 0.06], fmt=PCT, unit="%",
     note="Blended cost: £0.3bn term loan (Oct-26), €1bn 5.5yr bond (Nov-26), RCF. BB+ credit rating. Interest also charged on in-year acquisitions (timing row).", yellow=True)
drow("acq_t", "Acquisition timing (share of year owned)", [None, None, 0.42, 0, 0, 0, 0, 0], fmt="0.00", unit="x",
     note="BSIF effective 31 Jul 2026 → c.5/12 of the year.")
drow("tax", "Effective tax rate (adjusted)", [None, None, 0.24, 0.24, 0.24, 0.24, 0.24, 0.24], fmt=PCT, unit="%",
     note="FY25 adjusted ETR 22% (FY24 30%). UK main rate 25%; US pellet business lower.", yellow=True)
drow("tax_hist", "Adjusted tax charge (historic only)", [213.0, 137.6, None, None, None, None, None, None])
drow("shares", "Weighted average shares", [383.2, 352.8, 340, 337, 337, 337, 337, 337], fmt=NUM1, unit="m",
     note="c.337m voting shares at 29 Jul 2026. Buyback paused after BSIF; assumed flat (no resumption).")
drow("dps_g", "DPS growth", [None, None, None, 0.10, 0.10, 0.10, 0.10, 0.10], fmt=PCT, unit="%",
     note="CMD: DPS CAGR >10% 2027-31. FY26 guided at 32.2p (+11%).", yellow=True)
drow("dps", "Dividend per share (historic + FY26 guided)", [26.0, 29.0, 32.2, None, None, None, None, None], fmt=PENCE, unit="p")
drow("wc", "Working capital inflow / (outflow)", [122, 86, -50, 400, 100, 0, 0, 0],
     note="H1-26 outflow £175m (ROC build). CMD: c.£0.5bn inflow as Renewables Obligation ends (Mar-27). Assume £400m 2027 + £100m 2028.", yellow=True)
drow("mcap", "Maintenance & other capex", [None, 104, 130, 140, 140, 140, 130, 110],
     note="FY26 guide c.£130m maintenance (total c.£210-250m incl. BSIF).")
drow("gcap", "Growth capex", [None, 98, 100, 300, 200, 60, 40, 40],
     note="Committed only: 710MW BESS, OCGTs, Cruachan +40MW (c.£80m), 130MW solar (£120m). Uncommitted '>£1bn' CMD growth NOT modelled.", yellow=True)
drow("capex_hist", "Total capex (historic)", [321, 202, None, None, None, None, None, None])
drow("acq", "Acquisitions (EV incl. assumed debt)", [0, 0, 1127, 0, 0, 0, 0, 0],
     note="2026: BSIF EV c.£1,082m (equity £561m) + Flexitricity £36m + Bluefield Services £9m.")
drow("div_cash", "Dividends paid (cash)", [93.5, 95.7, None, None, None, None, None, None],
     note="Forecast = prior-year final + current-year interim; modelled as 60%/40% split of DPS.")
drow("bb", "Share buybacks", [115.4, 221.1, 48, 0, 0, 0, 0, 0],
     note="2026: c.£48m (incl. £7m for share plans) before pause. CMD: buyback paused while growth investment pursued.")
drow("oth", "Other net debt movements (EGL, leases, FX, restructuring)", [-118.9, -120.7, 0, 0, 0, 0, 0, 0],
     note="Historic plug reconciling to reported net debt (FY24 includes £161m EGL).")

# ==== SECTION: SAVE ====
for ws in wb.worksheets[1:]:
    ws.freeze_panes = "C4"

wb.save(OUT_DIR / "Drax_Initiation_Model.xlsx")
rows = {k: globals()[k] for k in ("seg_rows", "drv", "sc", "fr", "vr", "sr") if k in globals()}
json.dump(rows, open(OUT_DIR / "rows.json", "w"), indent=1)
print(f"saved {OUT_DIR / 'Drax_Initiation_Model.xlsx'}")
