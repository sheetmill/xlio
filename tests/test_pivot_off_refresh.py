"""Pivot tables refreshed while a field is on no axis (capture ``pivot_off_refresh``)."""

from __future__ import annotations

import pytest
from capture import pivot_off_refresh as suite

from tests.test_pivot_field_moves import _compared, _excel, stepped


@pytest.mark.parametrize("case", list(suite.CASES))
def test_a_refresh_empties_a_field_off_the_table_or_keeps_it(case):
    """Taken off, refreshed over a changed source and put back, as Excel writes each."""
    data = (suite.FILES / f"{case}.xlsx").read_bytes()
    for n in (1, 2, 3):
        rows = _excel(case, suite.SUITE)[n]
        data = stepped(data, rows, n == 2)
        ours, excel = (_compared(r) for r in (suite.records(data), rows))
        assert (n, ours) == (n, excel)
