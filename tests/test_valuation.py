"""Valuation logic checks."""


def val(built, key):
    return built["wb"]["Valuation"][built["rows"]["vr"][key].replace("$", "")].value


def test_terminal_value_share_is_sensible(built):
    """A terminal value above 75% of EV would mean the forecast years barely matter."""
    assert 0 < val(built, "tv_share") < 0.75
