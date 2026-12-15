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


# ==== SECTION: SAVE ====
for ws in wb.worksheets[1:]:
    ws.freeze_panes = "C4"

wb.save(OUT_DIR / "Drax_Initiation_Model.xlsx")
rows = {k: globals()[k] for k in ("seg_rows", "drv", "sc", "fr", "vr", "sr") if k in globals()}
json.dump(rows, open(OUT_DIR / "rows.json", "w"), indent=1)
print(f"saved {OUT_DIR / 'Drax_Initiation_Model.xlsx'}")
