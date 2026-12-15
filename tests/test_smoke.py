"""Smoke test: the build script runs and produces a workbook."""


def test_workbook_is_created(built):
    assert built["path"].exists()
    assert len(built["wb"].sheetnames) >= 1
