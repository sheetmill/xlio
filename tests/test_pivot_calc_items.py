"""Pivot tables with calculated items refreshed, as Excel refreshes them on both platforms (capture
``pivot_calc_items``)."""

from __future__ import annotations

import re

import pytest
from capture import pivot_calc_items, pivot_slicers

from tests.test_pivot_refresh import _rows
from tests.test_pivot_slicers import CAPTURES, _captured, _plain, _refreshed

REFUSED = {
    "a_fn": "two data fields of one field", "a_show": "two data fields of one field",
    "a_avg": "two data fields of one field", "a_axpage": "a page field with calculated items",
    "b_avg": "an average, standard deviation or variance",
    "c_subfn": "subtotals by function",
}  # fmt: skip
"""The cases Excel refuses to refresh, and how the refresh does."""
LOOSE = {"u_rc", "u_rci", "u_q", "u_p1", "u_pm", "u_ops", "a_chain", "a_qnorm"}
"""The cases whose formulas are written as a person types them (``=East+West``), not as Excel saves
them (``Region[East]+Region[West]``): the refresh keeps the stored text."""


def _compared(rows: list[list[str]], case: str) -> list[str]:
    out = _plain(rows, case)
    if case in LOOSE:
        out = [re.sub(r'(<calculatedItem formula=)"[^"]*"', r"\1", r) for r in out]
    return [r.replace("&gt;", ">") for r in out]  # Windows escapes it, the Mac does not


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", pivot_calc_items.CASES)
def test_refreshed_as_excel_refreshes_it(case, platform):
    """Every part (the calculated items among them) and cell."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_calc_items.tsv", case)
    data = pivot_calc_items.before(case)
    if case in REFUSED:
        assert [r[0] for r in rows] == ["refused"]
        unchanged = _rows(CAPTURES / "windows" / "pivot_calc_items.tsv", "u_rc")
        refresh = _captured(unchanged, pivot_calc_items.before("u_rc"))
        with pytest.raises(ValueError, match=REFUSED[case]):
            _refreshed(data, refresh, platform)
        return
    after = _refreshed(data, _captured(rows, data), platform)
    assert _compared(pivot_slicers.records(after), case) == _compared(rows, case)
