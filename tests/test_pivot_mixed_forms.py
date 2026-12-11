"""Row fields in different forms, and values alone in the classic layout."""

from __future__ import annotations

import dataclasses
import io
import re

import pytest
from capture import pivot_mixed_forms as suite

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
def test_row_fields_of_mixed_forms_and_values_alone(case, platform):
    rows = _captured(case, platform)
    ours = _plain(suite.records(_refreshed(case, platform, _given(rows))))
    if "shown" in case:  # the base's extension left saying nothing, which Excel's save drops
        empty = r'<ext uri="\{962EF5D1[^"]*"[^>]*><x14:pivotTableDefinition [^>]*/></ext>'
        ours = [re.sub(empty, "", row) for row in ours]
    assert ours == _plain(rows)
