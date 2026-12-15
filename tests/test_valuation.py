"""Valuation logic checks."""


def val(built, key):
    return built["wb"]["Valuation"][built["rows"]["vr"][key].replace("$", "")].value


def test_terminal_value_share_is_sensible(built):
    """A terminal value above 75% of EV would mean the forecast years barely matter."""
    assert 0 < val(built, "tv_share") < 0.75


def test_target_price_rounded_to_5p(built):
    tp = val(built, "tp")
    assert tp > 0 and tp % 5 == 0


def test_rating_follows_return_rule(built):
    tsr = val(built, "tsr")
    expected = "BUY" if tsr > 0.15 else "SELL" if tsr < 0 else "HOLD"
    assert val(built, "rating") == expected


def test_scenarios_are_ordered(built):
    ws = built["wb"]["Valuation"]
    r = built["rows"]["sr"]["ps"]
    assert ws[f"C{r}"].value < ws[f"D{r}"].value < ws[f"E{r}"].value
