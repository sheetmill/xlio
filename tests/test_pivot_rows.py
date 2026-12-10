"""Pivot tables with the values field on the rows, and their own formats, as Excel refreshes them.

The refresh is Excel's own, read back from the capture; ours from it gives Excel's cells and parts
(captures ``pivot_formats_rows``, ``pivot_more_layouts``, ``pivot_function_formats``)."""

from __future__ import annotations

import dataclasses

import pytest
from capture import pivot_formats_rows, pivot_function_formats, pivot_more_layouts

from tests.test_pivot_refresh import CAPTURES, _captured, _layouts, _resaved, _rows
from xlio._pivot_write import ALL_ITEMS, value_rows

PLATFORMS = ["windows", "mac"]


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("case", list(pivot_formats_rows.CASES))
def test_formats_drawn_over_every_form(case, platform):
    """Four records drawn at random in each form and place of the values field."""
    ours, excel = _layouts(case, platform, pivot_formats_rows)
    assert _resaved(ours) == _resaved(excel)


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("case", list(pivot_more_layouts.CASES))
def test_layout_options_with_the_values_on_the_rows(case, platform):
    """Labels repeated, blank lines in each data field's block, a collapsed item's line per data
    field, subtotals by function ("East Count of Amount", once per data field)."""
    ours, excel = _layouts(case, platform, pivot_more_layouts)
    assert _resaved(ours) == _resaved(excel)


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("case", list(pivot_function_formats.CASES))
def test_formats_beside_subtotals_by_function(case, platform):
    """Each subtotal flag selects its function's lines; an item's values are its block."""
    ours, excel = _layouts(case, platform, pivot_function_formats)
    assert _resaved(ours) == _resaved(excel)


def test_a_collapsed_item_two_fields_before_the_values_is_refused():
    rows = _rows(CAPTURES / "windows" / "pivot_more_layouts.tsv", "folded_tabular_last")
    refresh = _captured(rows)
    assert any(len(line.members) == 1 for line in refresh.row_lines)

    class Table:  # a third row field between
        row_fields = (0, 1, 2, -2)
        data_fields = (None,)
        _outline_data, _compact_data = False, True

    from xlio import PivotField

    table = Table()
    table.fields = [PivotField(n, None) for n in ("Region", "Product", "Year")]  # type: ignore[attr-defined]
    items = dict(refresh.items)
    with pytest.raises(ValueError, match="two fields or more before the values field"):
        value_rows(table, dataclasses.replace(refresh, items=items))  # type: ignore[arg-type]
    assert ALL_ITEMS == 1048832
