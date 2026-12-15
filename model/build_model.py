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

# ==== SECTION: SAVE ====
for ws in wb.worksheets[1:]:
    ws.freeze_panes = "C4"

wb.save(OUT_DIR / "Drax_Initiation_Model.xlsx")
rows = {k: globals()[k] for k in ("seg_rows", "drv", "sc", "fr", "vr", "sr") if k in globals()}
json.dump(rows, open(OUT_DIR / "rows.json", "w"), indent=1)
print(f"saved {OUT_DIR / 'Drax_Initiation_Model.xlsx'}")
