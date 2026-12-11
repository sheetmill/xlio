"""Collapsed items among the column fields, refreshed (capture ``pivot_collapsed_columns``)."""

from __future__ import annotations

import dataclasses
import io

import pytest
from capture import pivot_collapsed_columns as suite

import xlio.edit
from tests.test_pivot_group_changes import _plain
from tests.test_pivot_no_style import given
from tests.test_pivot_refresh import CAPTURES, _rows
from xlio import PivotLine
from xlio._pivot import ALL_ITEMS
from xlio.edit import PivotRefresh


def _refreshed(case: str, platform: str, refresh) -> bytes:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(suite._base(case)), platform=platform) as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(out)
    return out.getvalue()


def _given(rows: list) -> PivotRefresh:
    """The refresh as a caller gives it: a collapsed item's line without its hidden levels."""
    refresh = given([r for r in rows if r[0] != "merge"])
    lines, previous = [], ()
    for line in refresh.column_lines:
        previous = (*previous[: line.repeat], *line.members)
        shown = previous[:1] if previous[:1] == (ALL_ITEMS,) else tuple(
            m for m in previous if m != ALL_ITEMS)  # fmt: skip
        lines.append(PivotLine(line.type, 0, shown))
    return dataclasses.replace(refresh, column_lines=lines)


def _captured(case: str, platform: str) -> list:
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    return _rows(folder / f"{suite.SUITE}.tsv", case)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(suite.CASES))
def test_collapsed_column_items(case, platform):
    rows = _captured(case, platform)
    data = _refreshed(case, platform, _given(rows))
    assert _plain(suite.records(data)) == _plain(rows)


@pytest.mark.parametrize("case", ["c1_one", "cc_one", "cc_one_first", "t2_next"])
def test_a_collapsed_item_given_as_its_total(case):
    """As a computation gives it, a line of totals: an item's line all the same."""
    refresh = _given(_captured(case, "windows"))
    deepest = max(len(line.members) for line in refresh.column_lines)
    lines = [
        dataclasses.replace(line, type="default")
        if line.type == "data" and len(line.members) < deepest else line
        for line in refresh.column_lines
    ]  # fmt: skip
    assert lines != list(refresh.column_lines)
    totals = dataclasses.replace(refresh, column_lines=lines)
    ours = [suite.records(_refreshed(case, "windows", r)) for r in (totals, refresh)]
    assert _plain(ours[0]) == _plain(ours[1])
