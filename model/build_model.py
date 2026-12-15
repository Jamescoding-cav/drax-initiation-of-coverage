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
    "Flexgen other (OCGT, BESS, Energy Solutions, Flexitricity)": [51, 49, 75, 110, 170, 250, 260, 265],
    "Solar & Wind (BSIF from Aug-26)": [0, 0, 60, 140, 155, 170, 170, 170],
    "Other costs & eliminations": [-82, -67, -45, -55, -55, -55, -57, -58],
}
seg_notes = {
    "Pellet Production": "FY25: 129 (FY24 143). H1-26: 64. Lower internal transfer price from 2027; post-Mar-31 third-party sales only.",
    "Biomass Generation": "FY25: 725. H1-26: 159 (H1-25: 332). 2027 = Q1 under RO + 9 months CfD + c.2TWh summer merchant. 2028-30 = CfD (6TWh collar, £109.90/MWh 2012 real) + merchant above collar + system support. 2031 = Q1 only; no support assumed after Mar-31.",
    "Pumped Storage & Hydro": "FY25: 111. H1-26: 47. Cruachan units 3-4 out until 2027 (SPEN grid fault); +40MW refurbishment from 2027.",
    "Flexgen other (OCGT, BESS, Energy Solutions, Flexitricity)": "FY25 Energy Solutions I&C 54 + SME (5). H1-26: ES 27, OCGT 4, Flexitricity (1). 3 OCGTs (c.0.3GW each) + 710MW BESS (FID) commissioning 2027-28.",
    "Solar & Wind (BSIF from Aug-26)": "BSIF FY25 EBITDA c.£130m (Drax H1-26). Consolidated from 1 Aug 2026. +c.130MW CfD solar from 2028 (£120m FID, Oct-26). Flat after 2029: no uncommitted pipeline build modelled; degradation offsets inflation.",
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

r += 1
A[f"A{r}"] = "Scalar inputs"
A[f"A{r}"].font = BOLD
r += 1
sc = {}
def srow(key, label, val, fmt=NUM, note=None, yellow=False):
    global r
    A[f"A{r}"] = label
    A[f"A{r}"].font = BLACK
    A[f"C{r}"] = val
    A[f"C{r}"].font = BLUE
    A[f"C{r}"].number_format = fmt
    if yellow:
        A[f"C{r}"].fill = YFILL
    if note:
        A[f"K{r}"] = note
        A[f"K{r}"].font = NOTE
    sc[key] = f"Assumptions!$C${r}"
    r += 1

srow("nd23", "Net debt 31 Dec 2023", 1220, note="FY24 results.")
srow("nd_reported_25", "Net debt 31 Dec 2025 (reported, check)", 784, note="FY25 results: £783.6m (0.8x).")
srow("price", "Share price (p)", 895.0, fmt=PENCE, note="Close c.894.5p, 7 Dec 2026 (MarketScreener). Update before publishing.", yellow=True)
srow("shares_now", "Shares in issue for valuation (m)", 337.0, fmt=NUM1, note="Voting rights c.337m (29 Jul 2026).")
srow("eq25", "Opening equity 31 Dec 2025 (APPROX.)", 1690, note="APPROXIMATION: P/B c.1.47x on c.£2.48bn market cap (GuruFocus). Replace with AR25 balance sheet.")
srow("wc25", "Opening working capital incl. ROC assets 31 Dec 2025 (APPROX.)", 542, note="Proxy = renewable certificate assets £542.1m (FY25). Replace with AR25.")
srow("rf", "Risk-free rate (10y gilt)", 0.053, fmt=PCT, note="10y gilt c.5.2-5.35% Oct-Nov 2026 (Trading Economics).", yellow=True)
srow("erp", "Equity risk premium", 0.05, fmt=PCT, yellow=True)
srow("beta", "Equity beta", 1.0, fmt="0.00", note="Observed beta c.0.67 (StockAnalysis); 1.0 used to reflect policy and commodity risk.", yellow=True)
srow("kd", "Pre-tax cost of debt", 0.065, fmt=PCT, note="BB+ (S&P/Fitch); EUR bond Nov-26.", yellow=True)
srow("gear", "Target debt / (debt + equity)", 0.35, fmt=PCT, note="Leverage target 2.5x ND/EBITDA (CMD).", yellow=True)
srow("tterm", "Tax rate for WACC / terminal", 0.25, fmt=PCT)
srow("g", "Terminal growth (post-2031 business)", 0.0, fmt=PCT, note="0%: solar assets have finite lives and subsidy roll-off; offsets inflation on Flexgen.", yellow=True)
srow("t_ebitda_flex", "Terminal EBITDA: PSH + Flexgen other + Solar & Wind − Other", 520, note="2031E non-biomass EBITDA (517) held flat.", yellow=True)
srow("t_ebitda_pellet", "Terminal EBITDA: Pellet (third-party only)", 40, note="After DPS demand falls away; Canada under strategic review.", yellow=True)
srow("t_ebitda_bio", "Terminal EBITDA: Biomass Generation post-Mar-31 (base)", 0, note="BASE CASE ASSUMES NO SUPPORT AND NO OPERATION AFTER MARCH 2031. Bull case below.", yellow=True)
srow("t_da", "Terminal D&A", 250)
srow("t_capex", "Terminal maintenance capex", 120)
srow("dc_mw1", "Data centre Phase 1 (MW)", 100, note="Brookfield/Radiant partnership, 3 Nov 2026; Phase 1 up to 100MW from Q1 2028.")
srow("dc_mw2", "Data centre Phase 2 (MW)", 500, note="Phase 2 ambition 500MW 2028-31.")
srow("dc_mw3", "Data centre Phase 3 (MW)", 400, note="Balance to >1GW.")
srow("dc_p1", "Probability Phase 1", 0.7, fmt=PCT, yellow=True)
srow("dc_p2", "Probability Phase 2", 0.3, fmt=PCT, yellow=True)
srow("dc_p3", "Probability Phase 3", 0.1, fmt=PCT, yellow=True)
srow("dc_val", "Powered land value ($m per MW)", 1.0, fmt="0.00", note="CMD: provisional powered land value c.$1m/MW across all phases.")
srow("fx", "GBP/USD", 1.33, fmt="0.00", yellow=True)
srow("dc_disc", "Years to realise (discounting)", 2, fmt="0.0")
srow("m_psh", "SOTP multiple: Pumped Storage & Hydro (EV/EBITDA 2029E)", 10.0, fmt=MULT, note="Long-life, capacity-market backed. Below SSE (c.12-13x EV/EBITDA).", yellow=True)
srow("m_flex", "SOTP multiple: Flexgen other", 8.0, fmt=MULT, note="Merchant/ancillary heavy; discount to regulated peers.", yellow=True)
srow("m_sw", "SOTP multiple: Solar & Wind", 8.3, fmt=MULT, note="Equals Drax's own BSIF price: EV c.£1,082m / FY25 EBITDA c.£130m.", yellow=True)
srow("m_oth", "SOTP multiple: central costs", 8.0, fmt=MULT)
srow("m_pellet_t", "Multiple on post-2031 pellet EBITDA", 4.0, fmt=MULT)
srow("bio_mcap", "Biomass Operations maintenance capex (2027-31, £m pa)", 60)
srow("w_dcf", "Target price weight: DCF", 0.5, fmt=PCT)
srow("bull_bio", "Bull: post-2031 Biomass Generation EBITDA", 150, note="E.g. two units retained for stability services / data-centre supply.")
srow("bull_wacc_adj", "Bull: WACC adjustment", -0.005, fmt=PCT)
srow("bear_wacc_adj", "Bear: WACC adjustment", 0.005, fmt=PCT)
srow("bear_haircut", "Bear: haircut to explicit FCF and terminal non-biomass EBITDA", 0.15, fmt=PCT)


# ==== SECTION: SOURCES ====
S = wb.create_sheet("Sources")
S.column_dimensions["A"].width = 60
S.column_dimensions["B"].width = 110
src = [
    ("Drax FY2025 preliminary results (26 Feb 2026)", "https://www.drax.com/wp-content/uploads/2026/02/FY25-prelim-announcement-final.pdf"),
    ("Drax H1 2026 results (30 Jul 2026)", "https://www.drax.com/financial-news/half-year-results-for-the-six-months-ended-30-june-2026/"),
    ("Drax trading update and CMD (23 Nov 2026)", "https://www.investments.halifax.co.uk/research-centre/news-centre/article/?id=36369131&type=rns"),
    ("Low-carbon dispatchable CfD contract (5 Nov 2025)", "https://www.lse.co.uk/rns/DRX/low-carbon-dispatchable-cfd-contract-agreement-j6riaeny071v35r.html"),
    ("CfD heads of terms – Parliament written statement (10 Feb 2025)", "https://questions-statements.parliament.uk/written-statements/1763571"),
    ("BSIF completion (31 Jul 2026)", "https://www.drax.com/news/drax-completes-transformational-548-million-acquisition-of-solar-and-wind-assets/"),
    ("Data centre partnership with Brookfield & Radiant (3 Nov 2026)", "https://www.directorstalkinterviews.com/drax-partners-with-brookfield-to-develop-20bn-ai-data-centre-in-north-of-england/4121268956"),
    ("FCA closes investigation (18 Jun 2026)", "https://www.fca.org.uk/news/statements/fca-closes-investigation-drax-group-plc"),
    ("Ofgem audit closed (9 Dec 2026)", "https://www.itv.com/news/2026-12-09/complex-probe-into-how-drax-reports-biomass-sourcing-for-power-plant-closes"),
    ("Electricity Generator Levy increase to 55% (from 1 Jul 2026)", "https://www.gov.uk/government/publications/increase-in-the-rate-of-the-electricity-generator-levy/amended-rate-of-the-electricity-generator-levy-2026-to-2027"),
    ("Share price (7 Dec 2026)", "https://ca.marketscreener.com/quote/stock/DRAX-GROUP-PLC-4006894/valuation/"),
    ("Gilt yields", "https://tradingeconomics.com/united-kingdom/government-bond-yield/news/601531"),
]
S["A1"] = "Sources"; S["A1"].font = TITLE
for i, (a, b) in enumerate(src, start=3):
    S[f"A{i}"] = a; S[f"B{i}"] = b
    S[f"A{i}"].font = BLACK; S[f"B{i}"].font = BLACK



# ==== SECTION: FINANCIALS ====
Fs = wb.create_sheet("Financials")
Fs.column_dimensions["A"].width = 46
Fs.column_dimensions["B"].width = 6
for c in COLS:
    Fs.column_dimensions[c].width = 10
Fs.column_dimensions["K"].width = 50
Fs["A1"] = "Financials: segment EBITDA, P&L, cash flow, net debt, summary balance sheet"
Fs["A1"].font = TITLE

r = 3
header(Fs, r, "Segment Adj. EBITDA (£m)")
r += 1
fr = {}
def link_row(key, label, src_row, unit="£m", fmt=NUM):
    global r
    row(Fs, r, label, [f"=Assumptions!{c}{src_row}" for c in COLS], fmt=fmt, font=GREEN, unit=unit)
    fr[key] = r
    r += 1

link_row("pellet", "Pellet Production", seg_rows["Pellet Production"])
link_row("bg", "Biomass Generation", seg_rows["Biomass Generation"])
row(Fs, r, "Biomass Operations", [f"={c}{fr['pellet']}+{c}{fr['bg']}" for c in COLS], bold=True); fr["bio"] = r; r += 1
link_row("psh", "Pumped Storage & Hydro", seg_rows["Pumped Storage & Hydro"])
link_row("flex", "Flexgen other (OCGT, BESS, ES, Flexitricity)", seg_rows["Flexgen other (OCGT, BESS, Energy Solutions, Flexitricity)"])
row(Fs, r, "Flexgen", [f"={c}{fr['psh']}+{c}{fr['flex']}" for c in COLS], bold=True); fr["flexgen"] = r; r += 1
link_row("sw", "Solar & Wind", seg_rows["Solar & Wind (BSIF from Aug-26)"])
link_row("oth", "Other costs & eliminations", seg_rows["Other costs & eliminations"])
row(Fs, r, "Group Adj. EBITDA", [f"={c}{fr['bio']}+{c}{fr['flexgen']}+{c}{fr['sw']}+{c}{fr['oth']}" for c in COLS], bold=True); fr["ebitda"] = r
for c in COLS: Fs[f"{c}{r}"].border = TOP
r += 1
row(Fs, r, "Growth", [None] + [f"={c}{fr['ebitda']}/{p}{fr['ebitda']}-1" for p, c in zip(COLS, COLS[1:])], fmt=PCT, unit="%"); r += 1
row(Fs, r, "Non-biomass share of EBITDA", [f"=({c}{fr['flexgen']}+{c}{fr['sw']})/({c}{fr['bio']}+{c}{fr['flexgen']}+{c}{fr['sw']})" for c in COLS], fmt=PCT, unit="%"); fr["nonbio_share"] = r; r += 1
Fs[f"K{fr['ebitda']}"] = "Check: FY24 1,064 / FY25 947 reported"
Fs[f"K{fr['ebitda']}"].font = NOTE
r += 1


header(Fs, r, "Income statement (adjusted, £m)")
r += 1
link_row("da", "Depreciation & amortisation", drv["da"])
row(Fs, r, "Adjusted operating profit (EBIT)", [f"={c}{fr['ebitda']}-{c}{fr['da']}" for c in COLS], bold=True); fr["ebit"] = r; r += 1
# net finance: historic from assumptions, forecast = rate*(opening ND + acq*timing)
vals = [f"=Assumptions!C{drv['fin_hist']}", f"=Assumptions!D{drv['fin_hist']}"]
r_fin = r
ND_ROW_PLACEHOLDER = "{ND}"
for i, c in enumerate(FC):
    prev = COLS[COLS.index(c) - 1]
    vals.append(f"=Assumptions!{c}{drv['rate']}*({prev}{{ND}}+Assumptions!{c}{drv['acq']}*Assumptions!{c}{drv['acq_t']})")
row(Fs, r, "Net finance costs", vals); fr["fin"] = r; r += 1
row(Fs, r, "Adjusted profit before tax", [f"={c}{fr['ebit']}-{c}{fr['fin']}" for c in COLS], bold=True); fr["pbt"] = r; r += 1
vals = [f"=Assumptions!C{drv['tax_hist']}", f"=Assumptions!D{drv['tax_hist']}"] + [f"={c}{fr['pbt']}*Assumptions!{c}{drv['tax']}" for c in FC]
row(Fs, r, "Tax", vals); fr["taxc"] = r; r += 1
row(Fs, r, "Adjusted profit after tax", [f"={c}{fr['pbt']}-{c}{fr['taxc']}" for c in COLS], bold=True); fr["pat"] = r; r += 1
link_row("shares", "Weighted average shares", drv["shares"], unit="m", fmt=NUM1)
row(Fs, r, "Adjusted basic EPS", [f"={c}{fr['pat']}/{c}{fr['shares']}*100" for c in COLS], fmt=PENCE, unit="p", bold=True); fr["eps"] = r
Fs[f"K{r}"] = "Check: FY24 128.4p / FY25 137.7p reported"; Fs[f"K{r}"].font = NOTE; r += 1
vals = [f"=Assumptions!C{drv['dps']}", f"=Assumptions!D{drv['dps']}", f"=Assumptions!E{drv['dps']}"] + \
       [f"={COLS[COLS.index(c)-1]}{r}*(1+Assumptions!{c}{drv['dps_g']})" for c in COLS[3:]]
row(Fs, r, "Dividend per share", vals, fmt=PENCE, unit="p"); fr["dps"] = r; r += 1
row(Fs, r, "Dividend cover (EPS / DPS)", [f"={c}{fr['eps']}/{c}{fr['dps']}" for c in COLS], fmt=MULT, unit="x"); r += 1
r += 1


header(Fs, r, "Cash flow and net debt (£m)")
r += 1
row(Fs, r, "Adj. EBITDA", [f"={c}{fr['ebitda']}" for c in COLS]); fr["cf_ebitda"] = r; r += 1
link_row("wc", "Working capital inflow / (outflow)", drv["wc"])
row(Fs, r, "Tax paid", [f"=-{c}{fr['taxc']}" for c in COLS]); fr["taxp"] = r
Fs[f"K{r}"] = "Historic: equals adjusted tax charge (actual cash tax FY25 £109.5m; diff in 'other')"; Fs[f"K{r}"].font = NOTE; r += 1
row(Fs, r, "Net interest paid", [f"=-{c}{fr['fin']}" for c in COLS]); fr["intp"] = r; r += 1
vals = [f"=-Assumptions!C{drv['capex_hist']}", f"=-Assumptions!D{drv['capex_hist']}"] + [f"=-Assumptions!{c}{drv['mcap']}" for c in FC]
row(Fs, r, "Maintenance capex (historic: total capex)", vals, font=None); fr["mcap"] = r; r += 1
vals = [0, 0] + [f"=-Assumptions!{c}{drv['gcap']}" for c in FC]
row(Fs, r, "Growth capex", vals); fr["gcap"] = r; r += 1
row(Fs, r, "Free cash flow (pre-dividend, pre-M&A)", [f"=SUM({c}{fr['cf_ebitda']}:{c}{fr['gcap']})" for c in COLS], bold=True); fr["fcf"] = r; r += 1
row(Fs, r, "Acquisitions", [f"=-Assumptions!{c}{drv['acq']}" for c in COLS], font=GREEN); fr["acqcf"] = r; r += 1
vals = [f"=-Assumptions!C{drv['div_cash']}", f"=-Assumptions!D{drv['div_cash']}"] + \
       [f"=-({COLS[COLS.index(c)-1]}{fr['dps']}*0.6+{c}{fr['dps']}*0.4)*{c}{fr['shares']}/100" for c in FC]
row(Fs, r, "Dividends paid", vals); fr["divp"] = r; r += 1
row(Fs, r, "Share buybacks", [f"=-Assumptions!{c}{drv['bb']}" for c in COLS], font=GREEN); fr["bbp"] = r; r += 1
row(Fs, r, "Other (EGL, leases, FX, restructuring)", [f"=Assumptions!{c}{drv['oth']}" for c in COLS], font=GREEN); fr["othp"] = r; r += 1
row(Fs, r, "Change in net debt (decrease = +)", [f"={c}{fr['fcf']}+{c}{fr['acqcf']}+{c}{fr['divp']}+{c}{fr['bbp']}+{c}{fr['othp']}" for c in COLS], bold=True); fr["dnd"] = r; r += 1
vals = [f"={sc['nd23']}-C{fr['dnd']}"] + [f"={COLS[COLS.index(c)-1]}{r}-{c}{fr['dnd']}" for c in COLS[1:]]
row(Fs, r, "Closing net debt (incl. leases)", vals, bold=True); fr["nd"] = r
Fs[f"K{r}"] = "Check: FY24 992 / FY25 784 reported; H1-26 1,025"; Fs[f"K{r}"].font = NOTE; r += 1
row(Fs, r, "Net debt / Adj. EBITDA", [f"={c}{fr['nd']}/{c}{fr['ebitda']}" for c in COLS], fmt=MULT, unit="x"); fr["lev"] = r; r += 1
row(Fs, r, "Net debt / pro-forma EBITDA (2026 incl. full-year BSIF)", [None, None, f"=E{fr['nd']}/(E{fr['ebitda']}+75)"] + [None]*5, fmt=MULT, unit="x")
Fs[f"K{r}"] = "Adds c.£75m BSIF EBITDA for Jan-Jul 2026 (FY25 EBITDA c.£130m × 7/12)."; Fs[f"K{r}"].font = NOTE; r += 1
row(Fs, r, "FCF per share", [f"={c}{fr['fcf']}/{c}{fr['shares']}*100" for c in COLS], fmt=PENCE, unit="p"); fr["fcfps"] = r; r += 1
r += 1
# fill net debt placeholder in finance row
for c in FC:
    Fs[f"{c}{fr['fin']}"].value = Fs[f"{c}{fr['fin']}"].value.replace("{ND}", str(fr["nd"]))


header(Fs, r, "Summary balance sheet (£m) – forecast years")
r += 1
Fs[f"A{r}"] = "Opening 2025 position uses approximations (see Assumptions); 2024A not shown."
Fs[f"A{r}"].font = NOTE; r += 1
# Working capital
vals = [None, f"={sc['wc25']}"] + [f"={COLS[COLS.index(c)-1]}{r}-{c}{fr['wc']}" for c in FC]
row(Fs, r, "Net working capital (incl. ROC assets)", vals); fr["bs_wc"] = r; r += 1
r_fa = r
vals = [None, f"=D{r+2}+D{r+3}-D{fr['bs_wc']}"] + \
       [f"={COLS[COLS.index(c)-1]}{r}+Assumptions!{c}{drv['mcap']}+Assumptions!{c}{drv['gcap']}+Assumptions!{c}{drv['acq']}-{c}{fr['da']}" for c in FC]
row(Fs, r, "Fixed assets, goodwill & other (net)", vals); fr["bs_fa"] = r; r += 1
row(Fs, r, "Total net assets", [None] + [f"={c}{fr['bs_wc']}+{c}{fr['bs_fa']}" for c in COLS[1:]], bold=True); fr["bs_ta"] = r; r += 1
row(Fs, r, "Net debt", [None] + [f"={c}{fr['nd']}" for c in COLS[1:]]); fr["bs_nd"] = r; r += 1
vals = [None, f"={sc['eq25']}"] + [f"={COLS[COLS.index(c)-1]}{r}+{c}{fr['pat']}+{c}{fr['divp']}+{c}{fr['bbp']}+{c}{fr['othp']}" for c in FC]
row(Fs, r, "Shareholders' equity", vals); fr["bs_eq"] = r; r += 1
row(Fs, r, "Total capital (net debt + equity)", [None] + [f"={c}{fr['bs_nd']}+{c}{fr['bs_eq']}" for c in COLS[1:]], bold=True); fr["bs_cap"] = r; r += 1
row(Fs, r, "Balance check (should be 0)", [None] + [f"=ROUND({c}{fr['bs_ta']}-{c}{fr['bs_cap']},6)" for c in COLS[1:]]); fr["bs_chk"] = r; r += 1
row(Fs, r, "Return on equity", [None, None] + [f"={c}{fr['pat']}/AVERAGE({COLS[COLS.index(c)-1]}{fr['bs_eq']},{c}{fr['bs_eq']})" for c in FC], fmt=PCT, unit="%"); r += 1


# ==== SECTION: VALUATION ====
V = wb.create_sheet("Valuation")
V.column_dimensions["A"].width = 50
V.column_dimensions["B"].width = 6
for c in COLS:
    V.column_dimensions[c].width = 11
V.column_dimensions["K"].width = 60
V["A1"] = "Valuation: WACC, DCF, sum-of-the-parts, scenarios, target price (valuation date 31 Dec 2026)"
V["A1"].font = TITLE
r = 3
V[f"A{r}"] = "WACC"; V[f"A{r}"].font = BOLD; r += 1
vr = {}
def vrow(key, label, formula, fmt=NUM, note=None, bold=False):
    global r
    V[f"A{r}"] = label
    V[f"A{r}"].font = BOLD if bold else BLACK
    V[f"C{r}"] = formula
    V[f"C{r}"].number_format = fmt
    V[f"C{r}"].font = Font(name=F, size=10, bold=bold, color="008000" if formula.startswith("=Assumptions") else "000000")
    if note:
        V[f"K{r}"] = note; V[f"K{r}"].font = NOTE
    vr[key] = f"$C${r}"
    r += 1

vrow("ke", "Cost of equity", f"={sc['rf']}+{sc['beta']}*{sc['erp']}", PCT)
vrow("kd_at", "After-tax cost of debt", f"={sc['kd']}*(1-{sc['tterm']})", PCT)
vrow("wacc", "WACC", f"=(1-{sc['gear']})*{vr['ke']}+{sc['gear']}*{vr['kd_at']}", PCT, bold=True)
r += 1


V[f"A{r}"] = "DCF – unlevered free cash flow (£m)"; V[f"A{r}"].font = HDR
for c in ["A", "B"] + COLS: V[f"{c}{r}"].fill = HFILL
dcols = ["F", "G", "H", "I", "J"]
for c in dcols:
    V[f"{c}{r}"] = f"=Financials!{c}3"; V[f"{c}{r}"].font = HDR
r += 1
def dcf_row(key, label, fn, fmt=NUM, bold=False):
    global r
    V[f"A{r}"] = label; V[f"A{r}"].font = BOLD if bold else BLACK
    for c in dcols:
        V[f"{c}{r}"] = fn(c); V[f"{c}{r}"].number_format = fmt
        V[f"{c}{r}"].font = Font(name=F, size=10, bold=bold, color="008000" if fn(c).startswith("=Financials") or fn(c).startswith("=-Financials") else "000000")
    vr[key] = r
    r += 1
dcf_row("e", "Adj. EBITDA", lambda c: f"=Financials!{c}{fr['ebitda']}")
dcf_row("t", "Tax on EBIT", lambda c: f"=-(Financials!{c}{fr['ebit']})*Assumptions!{c}{drv['tax']}")
dcf_row("cx", "Capex (maintenance + growth)", lambda c: f"=Financials!{c}{fr['mcap']}+Financials!{c}{fr['gcap']}")
dcf_row("w", "Working capital", lambda c: f"=Financials!{c}{fr['wc']}")
dcf_row("u", "Unlevered FCF", lambda c: f"=SUM({c}{vr['e']}:{c}{vr['w']})", bold=True)
dcf_row("n", "Discount period (years)", lambda c: f"={dcols.index(c)+1}", fmt="0")
dcf_row("df", "Discount factor", lambda c: f"=1/(1+{vr['wacc']})^{c}{vr['n']}", fmt="0.000")
dcf_row("pv", "PV of FCF", lambda c: f"={c}{vr['u']}*{c}{vr['df']}")
r += 1
vrow("pv_sum", "Sum of PV (2027-31)", f"=SUM(F{vr['pv']}:J{vr['pv']})")
vrow("t_e", "Terminal EBITDA (2032, base)", f"={sc['t_ebitda_flex']}+{sc['t_ebitda_pellet']}+{sc['t_ebitda_bio']}")
vrow("t_fcf", "Terminal FCF", f"={vr['t_e']}-({vr['t_e']}-{sc['t_da']})*{sc['tterm']}-{sc['t_capex']}")
vrow("tv", "Terminal value at end-2031", f"={vr['t_fcf']}*(1+{sc['g']})/({vr['wacc']}-{sc['g']})")
vrow("tv_mult", "Implied terminal EV/EBITDA", f"={vr['tv']}/{vr['t_e']}", MULT)
vrow("pv_tv", "PV of terminal value", f"={vr['tv']}*J{vr['df']}")
vrow("ev", "Enterprise value", f"={vr['pv_sum']}+{vr['pv_tv']}", bold=True)
vrow("tv_share", "Terminal value as % of EV", f"={vr['pv_tv']}/{vr['ev']}", PCT)
vrow("nd26", "Less: net debt 31 Dec 2026E", f"=-Financials!E{fr['nd']}")
vrow("dc", "Plus: data centre option (risked)", f"=({sc['dc_mw1']}*{sc['dc_p1']}+{sc['dc_mw2']}*{sc['dc_p2']}+{sc['dc_mw3']}*{sc['dc_p3']})*{sc['dc_val']}/{sc['fx']}/(1+{vr['wacc']})^{sc['dc_disc']}",
     note="Risked MW × c.$1m/MW powered land value (CMD), in £, discounted 2 years.")
vrow("eqv", "Equity value", f"={vr['ev']}+{vr['nd26']}+{vr['dc']}", bold=True)
vrow("dcf_ps", "DCF value per share (p)", f"={vr['eqv']}/{sc['shares_now']}*100", PENCE, bold=True)
r += 1

V[f"A{r}"] = "Sum-of-the-parts (2029E EBITDA = first full year of committed portfolio; values discounted 2 years to end-2026)"; V[f"A{r}"].font = BOLD; r += 1
V[f"A{r}"] = "Part"; V[f"C{r}"] = "EBITDA"; V[f"D{r}"] = "Multiple"; V[f"E{r}"] = "Value £m"; V[f"F{r}"] = "p/share"
for c in "ACDEF": V[f"{c}{r}"].font = BOLD
r += 1
sotp_start = r
def sotp(label, ebitda_f, mult_f, note=None, value_f=None):
    global r
    V[f"A{r}"] = label; V[f"A{r}"].font = BLACK
    if ebitda_f:
        V[f"C{r}"] = ebitda_f; V[f"C{r}"].number_format = NUM; V[f"C{r}"].font = GREEN
    if mult_f:
        V[f"D{r}"] = mult_f; V[f"D{r}"].number_format = MULT; V[f"D{r}"].font = GREEN
    V[f"E{r}"] = value_f if value_f else f"=C{r}*D{r}/(1+{vr['wacc']})^2"
    V[f"E{r}"].number_format = NUM
    V[f"F{r}"] = f"=E{r}/{sc['shares_now']}*100"; V[f"F{r}"].number_format = PENCE
    if note:
        V[f"K{r}"] = note; V[f"K{r}"].font = NOTE
    r += 1
sotp("Pumped Storage & Hydro", f"=Financials!H{fr['psh']}", f"={sc['m_psh']}")
sotp("Flexgen other (OCGT, BESS, ES)", f"=Financials!H{fr['flex']}", f"={sc['m_flex']}")
sotp("Solar & Wind", f"=Financials!H{fr['sw']}", f"={sc['m_sw']}", note="At Drax's own BSIF purchase multiple.")
sotp("Central costs", f"=Financials!H{fr['oth']}", f"={sc['m_oth']}")
bio_npv = (f"=SUMPRODUCT((Financials!F{fr['bio']}:J{fr['bio']}*(1-{sc['tterm']})-{sc['bio_mcap']}),F{vr['df']}:J{vr['df']})"
           f"+{sc['t_ebitda_pellet']}*{sc['m_pellet_t']}*J{vr['df']}")
sotp("Biomass Operations: NPV of 2027-31 cash + post-2031 pellets", None, None,
     note="After-tax EBITDA less £60m pa maintenance, discounted at WACC; no generation after Mar-31.", value_f=bio_npv)
sotp("Less: committed growth capex still to spend (2027-29)", None, None, value_f=f"=SUM(Financials!F{fr['gcap']}:H{fr['gcap']})")
sotp("Plus: Renewables Obligation working-capital release (2027-28)", None, None, value_f=f"=(Financials!F{fr['wc']}+Financials!G{fr['wc']})")
sotp("Plus: data centre option (risked)", None, None, value_f=f"={vr['dc']}")
sotp("Less: net debt 31 Dec 2026E", None, None, value_f=f"={vr['nd26']}")
V[f"A{r}"] = "SOTP equity value"; V[f"A{r}"].font = BOLD
V[f"E{r}"] = f"=SUM(E{sotp_start}:E{r-1})"; V[f"E{r}"].number_format = NUM; V[f"E{r}"].font = BOLD
V[f"F{r}"] = f"=E{r}/{sc['shares_now']}*100"; V[f"F{r}"].number_format = PENCE; V[f"F{r}"].font = BOLD
vr["sotp_ps"] = f"$F${r}"
vr["sotp_eq"] = f"$E${r}"
r += 1
V[f"A{r}"] = "Non-biomass EV (first four lines) vs. current EV"; V[f"E{r}"] = f"=SUM(E{sotp_start}:E{sotp_start+3})"; V[f"E{r}"].number_format = NUM
vr["nonbio_ev"] = f"$E${r}"; r += 1
r += 1


V[f"A{r}"] = "Target price and rating"; V[f"A{r}"].font = BOLD; r += 1
vrow("tp_raw", "Blended value (DCF / SOTP weighted)", f"={sc['w_dcf']}*{vr['dcf_ps']}+(1-{sc['w_dcf']})*{vr['sotp_ps']}", PENCE)
vrow("tp", "12-month target price (p, rounded to 5p)", f"=ROUND({vr['tp_raw']}/5,0)*5", PENCE, bold=True)
vrow("px", "Current share price (p)", f"={sc['price']}", PENCE)
vrow("up", "Upside to target", f"={vr['tp']}/{vr['px']}-1", PCT, bold=True)
vrow("yld", "Plus 2027E dividend yield", f"=Financials!F{fr['dps']}/{vr['px']}", PCT)
vrow("tsr", "Total expected return", f"={vr['up']}+{vr['yld']}", PCT, bold=True)
V[f"A{r}"] = "Rating"; V[f"A{r}"].font = BOLD
V[f"C{r}"] = f'=IF({vr["tsr"]}>0.15,"BUY",IF({vr["tsr"]}<0,"SELL","HOLD"))'; V[f"C{r}"].font = BOLD
V[f"K{r}"] = "BUY if total return >15%; SELL if <0%; else HOLD."; V[f"K{r}"].font = NOTE
vr["rating"] = f"$C${r}"; r += 2

V[f"A{r}"] = "Market-implied multiples"; V[f"A{r}"].font = BOLD; r += 1
vrow("mcap", "Market cap (£m)", f"={sc['price']}*{sc['shares_now']}/100")
vrow("ev_mkt", "EV at current price (YE26E net debt) (£m)", f"={vr['mcap']}+Financials!E{fr['nd']}")
for y, c in [("2026E", "E"), ("2027E", "F"), ("2028E", "G")]:
    vrow(f"evx{y}", f"EV / EBITDA {y}", f"={vr['ev_mkt']}/Financials!{c}{fr['ebitda']}", MULT)
for y, c in [("2026E", "E"), ("2027E", "F"), ("2028E", "G")]:
    vrow(f"pe{y}", f"P/E {y}", f"={sc['price']}/Financials!{c}{fr['eps']}", MULT)
vrow("fcfy", "FCF yield 2026-28E average (pre-dividend)", f"=AVERAGE(Financials!E{fr['fcf']}:G{fr['fcf']})/{vr['mcap']}", PCT)
vrow("nb_cover", "Non-biomass SOTP EV less net debt, as % of market cap", f"=({vr['nonbio_ev']}+{vr['nd26']})/{vr['mcap']}", PCT,
     note="How much of today's market cap the non-biomass businesses alone justify.")
r += 1


V[f"A{r}"] = "Scenarios (DCF basis)"; V[f"A{r}"].font = BOLD
V[f"C{r}"] = "Bear"; V[f"D{r}"] = "Base"; V[f"E{r}"] = "Bull"
for c in "CDE": V[f"{c}{r}"].font = BOLD
r += 1
sr = {}
def scen(key, label, bear, base, bull, fmt=NUM):
    global r
    V[f"A{r}"] = label
    for c, f_ in zip("CDE", [bear, base, bull]):
        V[f"{c}{r}"] = f_; V[f"{c}{r}"].number_format = fmt
    sr[key] = r
    r += 1
scen("w", "WACC", f"={vr['wacc']}+{sc['bear_wacc_adj']}", f"={vr['wacc']}", f"={vr['wacc']}+{sc['bull_wacc_adj']}", PCT)
scen("hc", "FCF / terminal haircut", f"={sc['bear_haircut']}", "=0", "=0", PCT)
scen("bio", "Post-2031 Biomass Generation EBITDA", "=0", f"={sc['t_ebitda_bio']}", f"={sc['bull_bio']}")
scen("pv", "PV explicit FCF 2027-31",
     *[f"=SUMPRODUCT($F${vr['u']}:$J${vr['u']}*(1-{c}{{hc}}),1/(1+{c}{{w}})^$F${vr['n']}:$J${vr['n']})" for c in "CDE"])
for c in "CDE":
    V[f"{c}{sr['pv']}"].value = V[f"{c}{sr['pv']}"].value.replace("{hc}", str(sr["hc"])).replace("{w}", str(sr["w"]))
scen("te", "Terminal EBITDA",
     *[f"={sc['t_ebitda_flex']}*(1-{c}{sr['hc']})+{sc['t_ebitda_pellet']}+{c}{sr['bio']}" for c in "CDE"])
scen("tv", "PV terminal value",
     *[f"=({c}{sr['te']}-({c}{sr['te']}-{sc['t_da']})*{sc['tterm']}-{sc['t_capex']})/({c}{sr['w']}-{sc['g']})/(1+{c}{sr['w']})^5" for c in "CDE"])
scen("eq", "Equity value",
     *[f"={c}{sr['pv']}+{c}{sr['tv']}+{vr['nd26']}+{vr['dc']}*IF(\"{c}\"=\"C\",0,1)" for c in "CDE"])
scen("ps", "Value per share (p)", *[f"={c}{sr['eq']}/{sc['shares_now']}*100" for c in "CDE"], fmt=PENCE)
scen("upd", "vs current price", *[f"={c}{sr['ps']}/{sc['price']}-1" for c in "CDE"], fmt=PCT)
V[f"K{sr['eq']}"] = "Bear excludes the data-centre option."; V[f"K{sr['eq']}"].font = NOTE
r += 1


V[f"A{r}"] = "Sensitivity: DCF value per share (p) to WACC and terminal non-biomass EBITDA"; V[f"A{r}"].font = BOLD; r += 1
waccs = [-0.01, -0.005, 0, 0.005, 0.01]
tes = [420, 470, 520, 570, 620]
sens_cols = ["D", "E", "F", "G", "H"]
r0 = r
V[f"A{r0}"] = "Terminal EBITDA (£m) ↓ / WACC →"
for col, dw in zip(sens_cols, waccs):
    V[f"{col}{r0}"] = f"={vr['wacc']}+{dw}"; V[f"{col}{r0}"].number_format = PCT; V[f"{col}{r0}"].font = BOLD
for i, te in enumerate(tes):
    rr = r0 + 1 + i
    V[f"C{rr}"] = te; V[f"C{rr}"].font = BLUE; V[f"C{rr}"].number_format = NUM
    for col in sens_cols:
        w = f"{col}${r0}"
        tee = f"$C{rr}+{sc['t_ebitda_pellet']}+{sc['t_ebitda_bio']}"
        V[f"{col}{rr}"] = (f"=(SUMPRODUCT($F${vr['u']}:$J${vr['u']},1/(1+{w})^$F${vr['n']}:$J${vr['n']})"
                           f"+(({tee})-(({tee})-{sc['t_da']})*{sc['tterm']}-{sc['t_capex']})/({w}-{sc['g']})/(1+{w})^5"
                           f"+{vr['nd26']}+{vr['dc']})/{sc['shares_now']}*100")
        V[f"{col}{rr}"].number_format = '#,##0"p"'
r = r0 + 1 + len(tes) + 1


V[f"A{r}"] = "Peer reference (approximate, third-party data; check before publishing)"; V[f"A{r}"].font = BOLD; r += 1
peers = [
    ("SSE (UK integrated, regulated networks + renewables)", "c.12-13x LTM/fwd EV/EBITDA; c.13-14x FY27 P/E", "multiples.vc (Nov-26); MarketScreener"),
    ("Centrica (UK integrated, retail + flexible assets)", "c.4.8x LTM EV/EBITDA; c.13x P/E", "multiples.vc (Dec-26)"),
    ("RWE (European generation)", "c.13x P/E", "Simply Wall St"),
    ("BSIF take-out (UK solar & wind, Drax's own deal)", "c.8.3x EV/FY25 EBITDA", "Drax H1-26: EV c.£1,082m / EBITDA c.£130m"),
]
for p_, m_, s_ in peers:
    V[f"A{r}"] = p_; V[f"C{r}"] = m_; V[f"K{r}"] = s_; V[f"K{r}"].font = NOTE
    r += 1


# ==== SECTION: SAVE ====
for ws in wb.worksheets[1:]:
    ws.freeze_panes = "C4"

wb.save(OUT_DIR / "Drax_Initiation_Model.xlsx")
rows = {k: globals()[k] for k in ("seg_rows", "drv", "sc", "fr", "vr", "sr") if k in globals()}
json.dump(rows, open(OUT_DIR / "rows.json", "w"), indent=1)
print(f"saved {OUT_DIR / 'Drax_Initiation_Model.xlsx'}")
