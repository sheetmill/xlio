"""Pivot tables that filled cells keep from being drawn (capture ``pivot_blocked``)."""

from __future__ import annotations

import io

import pytest
from capture import pivot_blocked as suite

import xlio.edit
from tests.test_pivot_field_moves import _compared, stepped
from tests.test_pivot_refresh import CAPTURES, _rows


@pytest.mark.parametrize("case", list(suite.CASES))
def test_excel_asks_nothing_and_collapses_the_table(case):
    """No window but the workbook's; the parts and the cells as Excel leaves them."""
    rows = _rows(CAPTURES / f"{suite.SUITE}.tsv", case)
    ((_, _, shown),) = [r for r in rows if r[0] == "shown"]
    assert shown.count(";") == 1
    rows = [r for r in rows if r[0] != "shown"]
    data = (suite.FILES / f"{suite.CASES[case][0]}.xlsx").read_bytes()
    if case == "push":  # the cell the capture fills first
        out = io.BytesIO()
        with xlio.edit.open(io.BytesIO(data)) as package:
            package.sheet("Pivot").set(15, 1, "filled")
            package.save_to(out)
        data = out.getvalue()
    ours = stepped(data, rows, case == "refresh")
    kept = [_kept(_compared(r)) for r in (suite.records(ours), rows)]
    assert kept[0] == kept[1]


def _kept(rows: list[str]) -> list[str]:
    """The table's part and the cells: the cache is the refresh's, tested elsewhere."""
    return [r for r in rows if r.startswith(("cell", "part\txl/pivotTables/"))]


@pytest.mark.parametrize("case", list(suite.WINDOWS))
def test_excel_for_windows_asks_nothing(case):
    """Its alerts on, no window opens; with a filled cell in the way the table collapses."""
    rows = _rows(CAPTURES / "windows" / f"{suite.SUITE}.tsv", case)
    assert [r[2:] for r in rows if r[0] == "shown"] == [[""]]
    (part,) = [r[2] for r in rows if r[0] == "part" and "pivotTables" in r[1]]
    cells = {r[1] for r in rows if r[0] == "cell" and "ErrorCode.SPILL" in r[2]}
    free = case.endswith("_free")
    assert ('<location ref="A3" ' in part) is not free
    assert cells == (set() if free else {"Pivot!1,3"})
