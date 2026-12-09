"""Pivot tables with calculated items refreshed, as Excel refreshes them on both platforms (capture
``pivot_calc_items``)."""

from __future__ import annotations

import html
import re
import time

import pytest
from capture import pivot_calc_items, pivot_slicers

from tests.test_pivot_refresh import _rows
from tests.test_pivot_slicers import CAPTURES, _captured, _plain, _refreshed
from xlio._pivot_write import saved_form

REFUSED = {
    "a_fn": "two data fields of one field", "a_show": "two data fields of one field",
    "a_avg": "two data fields of one field", "a_axpage": "a page field with calculated items",
    "b_avg": "an average, standard deviation or variance",
    "c_subfn": "subtotals by function",
}  # fmt: skip
"""The cases Excel refuses to refresh, and how the refresh does."""
LOOSE = {"u_rc", "u_rci", "u_q", "u_p1", "u_pm", "u_ops", "a_chain", "a_qnorm"}
"""The cases whose formulas are written as a person types them (``=East+West``), which Excel
rewrites as it saves them (``Region[East]+Region[West]``): refused."""


def _compared(rows: list[list[str]], case: str) -> list[str]:
    # Windows escapes ">" in an attribute, the Mac does not
    return [r.replace("&gt;", ">") for r in _plain(rows, case)]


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
    if case in LOOSE:
        with pytest.raises(ValueError, match="not in the form Excel saves"):
            _refreshed(data, _captured(rows, data), platform)
        return
    after = _refreshed(data, _captured(rows, data), platform)
    assert _compared(pivot_slicers.records(after), case) == _compared(rows, case)


def test_the_form_excel_saves_a_formula_in():
    """Every formula Excel wrote in the capture is in it."""
    formulas = set()
    for case in pivot_calc_items.CASES:
        for row in _rows(CAPTURES / "windows" / "pivot_calc_items.tsv", case):
            formulas |= set(re.findall(r'<calculatedItem formula="([^"]*)"', "\t".join(row)))
    assert len(formulas) > 20
    assert [f for f in formulas if not saved_form(html.unescape(f))] == []
    for formula in (
        "'My Field'['It''s'+1]*2",
        'IF(A[1]>.5,"x y",TRUE)',
        "Région[Été]",
        "A[New York]",
    ):
        assert saved_form(formula)
    for formula in ("=A[1]", "A[1] + 2", "East", "A[1]+'West'", "ROUND(East,2)", "EW*2", "", "A["):
        assert not saved_form(formula)


@pytest.mark.parametrize("text", ["1", "a", "'", "A[", "#N", '"', "A[1]"])
def test_a_long_formula_is_read_at_once(text):
    started = time.perf_counter()
    assert not saved_form(text * 100_000 + " ")
    assert time.perf_counter() - started < 2
