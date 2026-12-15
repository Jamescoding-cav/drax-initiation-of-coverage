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


# ==== SECTION: SAVE ====
for ws in wb.worksheets[1:]:
    ws.freeze_panes = "C4"

wb.save(OUT_DIR / "Drax_Initiation_Model.xlsx")
rows = {k: globals()[k] for k in ("seg_rows", "drv", "sc", "fr", "vr", "sr") if k in globals()}
json.dump(rows, open(OUT_DIR / "rows.json", "w"), indent=1)
print(f"saved {OUT_DIR / 'Drax_Initiation_Model.xlsx'}")
