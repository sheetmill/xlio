"""Excel opens the pivot charts xlio copied, refreshes their table and saves them (capture
``pivot_copies``, both platforms)."""

from __future__ import annotations

import re

import pytest
from capture import pivot_copies as suite

from tests.test_pivot_refresh import CAPTURES, _rows


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize("case", suite.CASES)
def test_excel_keeps_each_chart_s_table_and_number(folder, case):
    rows = _rows(CAPTURES / folder / f"{suite.SUITE}.tsv", case)
    charts = [r[2] for r in rows if r[0] == "chart"]
    sheet, name = suite._table(case)
    assert {re.search(r"<c:name>\[[^]]*\]([^<]*)", x)[1] for x in charts} == {f"{sheet}!{name}"}
    numbers = sorted(int(re.search(r'<c:fmtId val="(\d+)"', x)[1]) for x in charts)
    moved, twice = case.startswith("cut"), case == "twice_moved"
    assert numbers == ([0, 1] if moved else [0, 0, 1, 2] if twice else [0, 0, 1])
    for xml in charts:  # its series still read the table
        assert re.findall(r"<c:val><c:numRef><c:f>([^!<]*)!", xml)[0] == sheet
