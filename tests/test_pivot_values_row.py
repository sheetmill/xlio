"""Pivot tables that show the Values row, refreshed (capture ``pivot_values_row``)."""

from __future__ import annotations

import io
import re

import pytest
from capture import pivot_values_row as suite

import xlio
import xlio.edit
from tests.test_pivot_group_changes import _plain
from tests.test_pivot_no_style import given
from tests.test_pivot_refresh import CAPTURES, _rows


def _refreshed(case: str, platform: str) -> tuple[list[str], list[str]]:
    """Ours and Excel's records of the refresh."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_values_row.tsv", case)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(suite._base(case)), platform=platform) as package:
        package.sheet("Pivot").refresh_pivot("PT", given(rows))
        package.save_to(out)
    return _bare(_plain(suite.records(out.getvalue()))), _bare(_plain(rows))


def _bare(rows: list[str]) -> list[str]:
    """Without the table's ``x14`` extension that says nothing, which a save by Excel leaves out."""
    empty = (
        r'<ext uri="\{962EF5D1[^"]*"[^>]*><x14:pivotTableDefinition(?: xmlns:xm="[^"]*")?/></ext>'
    )
    return [re.sub(empty, "", r) for r in rows]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(suite.CASES))
def test_a_refresh_shows_the_values_row(case, platform):
    ours, excel = _refreshed(case, platform)
    assert ours == excel
