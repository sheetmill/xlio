"""A field off a pivot table that a value is shown relative to (capture ``pivot_off_base``)."""

from __future__ import annotations

import pytest
from capture import pivot_off_base as suite

from tests.test_pivot_field_moves import _compared, _excel, stepped


@pytest.mark.parametrize("case", list(suite.CASES))
def test_a_refresh_keeps_the_items_a_value_is_relative_to(case):
    """Taken off, refreshed over a changed source and put back, as Excel writes each."""
    data = (suite.FILES / f"{case}.xlsx").read_bytes()
    for n in (1, 2, 3):
        rows = _excel(case, suite.SUITE)[n]
        data = stepped(data, rows, n == 2)
        ours, excel = (_compared(r) for r in (suite.records(data), rows))
        assert (n, ours) == (n, excel)
