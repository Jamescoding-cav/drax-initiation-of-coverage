"""Recalculate an openpyxl-built workbook with headless LibreOffice.

openpyxl writes formulas without their results, so anything that reads cached
values (pandas, openpyxl with data_only=True) sees None. LibreOffice opens the
file, calculates every formula and saves a copy that holds the results.

Usage: python scripts/recalc.py path/to/workbook.xlsx
"""
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path


def recalc(path):
    """Recalculate `path` and return the path of the copy that holds the results."""
    path = Path(path)
    out = path.with_name(path.stem + "_calc.xlsx")
    with tempfile.TemporaryDirectory() as tmp:
        subprocess.run(
            ["soffice", "--headless", "--calc", "--convert-to", "xlsx", "--outdir", tmp, str(path)],
            check=True, capture_output=True, timeout=300,
        )
        shutil.copy(Path(tmp) / path.name, out)
    return out


if __name__ == "__main__":
    print(recalc(sys.argv[1]))
