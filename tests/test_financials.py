"""Financial statements must reproduce Drax's reported history."""
import pytest


def fin(built, key, col):
    return built["wb"]["Financials"][f"{col}{built['rows']['fr'][key]}"].value


@pytest.mark.parametrize("col,reported", [("C", 1064), ("D", 947)])
def test_group_ebitda_matches_reported(built, col, reported):
    assert fin(built, "ebitda", col) == pytest.approx(reported, abs=0.5)


@pytest.mark.parametrize("col,reported", [("C", 128.4), ("D", 137.7)])
def test_historic_eps_matches_reported(built, col, reported):
    """Adjusted basic EPS, FY25 prelim results."""
    assert fin(built, "eps", col) == pytest.approx(reported, abs=0.5)


@pytest.mark.parametrize("col,reported", [("C", 992), ("D", 784)])
def test_historic_net_debt_matches_reported(built, col, reported):
    """Net debt including leases, FY24 and FY25 results."""
    assert fin(built, "nd", col) == pytest.approx(reported, abs=1)


@pytest.mark.parametrize("col", ["D", "E", "F", "G", "H", "I", "J"])
def test_balance_sheet_balances(built, col):
    assert fin(built, "bs_chk", col) == pytest.approx(0, abs=1e-6)


def test_2029_ebitda_within_management_range(built):
    """CMD (23 Nov 2026) targets £800-900m adjusted EBITDA in 2029; we aim to sit inside it, not above."""
    assert 800 <= fin(built, "ebitda", "H") <= 900
