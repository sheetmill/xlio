"""Formats and layouts Excel 2003 left, refreshed (capture ``pivot_old_formats``)."""

from __future__ import annotations

import io
import re

import pytest
from capture import pivot_old_formats as suite

import xlio.edit
from tests.test_pivot_group_changes import _plain
from tests.test_pivot_no_style import given
from tests.test_pivot_refresh import CAPTURES, _rows

_REFUSED = {
    **{c: "AutoFormat" for c in suite.CASES if c.startswith("auto")},
    **dict.fromkeys(("classic_no_data_rows", "classic_no_data_columns"), "draws a placeholder"),
}  # fmt: skip
# the base's values field on the columns without its colFields, which Excel refuses to refresh
_NOT_OPENED = ("classic_compact_rows_two", "classic_style_two")

PLATFORMS = [  # a capture's Windows half may follow the Mac's
    p for p, folder in (("windows", CAPTURES / "windows"), ("mac", CAPTURES))
    if (folder / "pivot_old_formats.tsv").exists()
]  # fmt: skip


def refreshed(case: str, platform: str) -> tuple[list[str], list[str]]:
    """Ours and Excel's records of the refresh."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_old_formats.tsv", case)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(suite._base(case)), platform=platform) as package:
        package.sheet("Pivot").refresh_pivot("PT", given(rows))
        package.save_to(out)
    return _alike(_plain(suite.records(out.getvalue())), case), _alike(_plain(rows), case)


def _alike(rows: list[str], case: str) -> list[str]:
    """Without the numbers of differential formats, which Excel's save gives anew."""
    rows = [re.sub(r' dxfId="\d+"', "", r) for r in rows]
    if case == "version_3":  # its base's extension, which no table of Excel 2007's has
        rows = [re.sub(r'<ext uri="\{962EF5D1[^"]*".*?</ext>', "", r) for r in rows]
    return rows


@pytest.mark.parametrize("platform", PLATFORMS)
@pytest.mark.parametrize("case", [c for c in suite.CASES if c not in _NOT_OPENED])
def test_a_refresh_as_excel_writes_it(case, platform):
    if case in _REFUSED:
        with pytest.raises(ValueError, match=_REFUSED[case]):
            refreshed(case, platform)
        return
    ours, excel = refreshed(case, platform)
    assert ours == excel
