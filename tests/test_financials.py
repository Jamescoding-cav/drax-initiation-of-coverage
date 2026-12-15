"""Financial statements must reproduce Drax's reported history."""
import pytest


def fin(built, key, col):
    return built["wb"]["Financials"][f"{col}{built['rows']['fr'][key]}"].value


@pytest.mark.parametrize("col,reported", [("C", 1064), ("D", 947)])
def test_group_ebitda_matches_reported(built, col, reported):
    assert fin(built, "ebitda", col) == pytest.approx(reported, abs=0.5)
