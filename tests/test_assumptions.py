"""Inputs must tie to Drax's reported numbers."""

REPORTED_GROUP_EBITDA = {"C": 1064, "D": 947}  # FY24, FY25 adjusted EBITDA (£m), FY25 prelim results


def test_segment_ebitda_ties_to_reported(built):
    ws = built["wb"]["Assumptions"]
    seg_rows = built["rows"]["seg_rows"].values()
    for col, reported in REPORTED_GROUP_EBITDA.items():
        assert sum(ws[f"{col}{r}"].value for r in seg_rows) == reported
