"""Options of the PivotTable Options dialog, refreshed (capture ``pivot_table_options``)."""

from __future__ import annotations

import dataclasses
import io

import pytest
from capture import pivot_table_options as suite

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
    """The refresh as a caller gives it, from the capture's rows."""
    rows = [r for r in rows if r[0] not in ("merge", "name", "breaks", "sheetPr")]
    if not any("Records" in r[1] for r in rows if r[0] == "part"):  # saved without them
        rows += [r for r in suite.records(suite._base("titles_r1"))
                 if r[0] == "part" and "Records" in r[1]]  # fmt: skip
    refresh = given(rows)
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
def test_options_of_the_dialog(case, platform):
    rows = _captured(case, platform)
    if case == "head_rc_merge":  # Excel merges the labels a row too low
        with pytest.raises(ValueError, match="labels merged and its field headers hidden"):
            _refreshed(case, platform, _given(rows))
        return
    data = _refreshed(case, platform, _given(rows))
    assert _plain(suite.records(data)) == _plain(rows)
