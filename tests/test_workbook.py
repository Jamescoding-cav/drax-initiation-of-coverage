"""Workbook-wide checks."""

ERRORS = ("#VALUE!", "#REF!", "#DIV/0!", "#NAME?", "#N/A", "#NUM!", "#NULL!", "Err:")


def test_no_formula_errors(built):
    bad = [
        f"{ws.title}!{c.coordinate} = {c.value}"
        for ws in built["wb"]
        for row in ws.iter_rows()
        for c in row
        if isinstance(c.value, str) and c.value.startswith(ERRORS)
    ]
    assert not bad, bad
