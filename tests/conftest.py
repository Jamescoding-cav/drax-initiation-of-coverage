"""Shared fixtures: build the workbook once per test session and recalculate it."""
import json
import subprocess
import sys
from pathlib import Path

import pytest
from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))
from recalc import recalc  # noqa: E402


@pytest.fixture(scope="session")
def built(tmp_path_factory):
    out = tmp_path_factory.mktemp("build")
    subprocess.run([sys.executable, str(ROOT / "model" / "build_model.py"), str(out)], check=True)
    xlsx = out / "Drax_Initiation_Model.xlsx"
    calc = recalc(xlsx)
    return {
        "path": xlsx,
        "wb": load_workbook(calc, data_only=True),
        "rows": json.loads((out / "rows.json").read_text()),
    }
