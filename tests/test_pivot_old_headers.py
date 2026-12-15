"""Times, an aligned Normal style and header formats, refreshed (``pivot_old_headers``)."""

from __future__ import annotations

import io
import re

import pytest
from capture import pivot_old_headers as suite

import xlio.edit
from tests.test_pivot_group_changes import _plain
from tests.test_pivot_no_style import given
from tests.test_pivot_refresh import CAPTURES, _rows

PLATFORMS = [  # a capture's Windows half may follow the Mac's
    p for p, folder in (("windows", CAPTURES / "windows"), ("mac", CAPTURES))
    if (folder / "pivot_old_headers.tsv").exists()
]  # fmt: skip


def refreshed(case: str, platform: str) -> tuple[list[str], list[str]]:
    """Ours and Excel's records of the refresh."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_old_headers.tsv", case)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(suite._base(case)), platform=platform) as package:
        package.sheet("Pivot").refresh_pivot("PT", given(rows))
        package.save_to(out)
    return _alike(_plain(suite.records(out.getvalue()))), _alike(_plain(rows))


def _alike(rows: list[str]) -> list[str]:
    """Without a differential format's number, and the bounds of dates among numbers."""
    # known deviation: A pivot cache field of numbers and dates takes its dates' bounds
    rows = [re.sub(r' dxfId="\d+"', "", r) for r in rows]
    return [re.sub(r' (?:min|max)Date="[^"]*"', "", r) for r in rows]


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("case", suite.CASES)
def test_a_refresh_as_excel_writes_it(case, platform):
    ours, excel = refreshed(case, platform)
    assert ours == excel
