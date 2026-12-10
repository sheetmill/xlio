"""Grouped tables refreshed after their source no longer fits the grouping, and filters by value on
grouped fields (capture ``pivot_group_changes``, both platforms)."""

from __future__ import annotations

import io
import re

import pytest
from capture import pivot_group_changes as suite

import xlio
import xlio.edit
from tests.test_pivot_refresh import (
    CAPTURES,
    _captured,
    _flipped,
    _for_mac,
    _normal,
    _resaved,
    _rows,
)


def _plain(rows: list) -> list[str]:
    """Rows alike however a save writes them: an attribute's ``>``, the order of a font's elements
    and of a pivot field's attributes, a number's last digits."""

    def font(m: re.Match[str]) -> str:
        return "<font>" + "".join(sorted(re.findall(r"<[^>]*>", m[1]))) + "</font>"

    out = []
    rows = [["\t".join(r).replace('numFmtId="165"', 'numFmtId="164"')] for r in rows]
    for row in _resaved(_flipped(_for_mac(_normal(rows)))):
        row = re.sub(r"\s+/>", "/>", row.replace("&gt;", ">"))
        row = re.sub(r"<font>(.*?)</font>", font, row)
        row = row.replace("<patternFill/>", '<patternFill patternType="none"/>')
        out.append(re.sub(r'(?<=<n v=")[^"]*', lambda m: repr(float(m[0])), row))
    return out


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(suite.CASES))
def test_a_grouped_table_refreshed(case, platform):
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_group_changes.tsv", case)
    if case == "blank_numbers_text":  # a file Excel does not open again
        with (xlio.edit.open(io.BytesIO(suite._base(case)), platform=platform) as package,
              pytest.raises(ValueError, match="joins the numbers")):  # fmt: skip
            package.sheet("Pivot").refresh_pivot("PT", _captured(rows))
        return
    with xlio.edit.open(io.BytesIO(suite._base(case)), platform=platform) as package:
        package.sheet("Pivot").refresh_pivot("PT", _captured(rows))
        out = io.BytesIO()
        package.save_to(out)
    assert _plain(suite.records(out.getvalue())) == _plain(rows)
