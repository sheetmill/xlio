"""Tables that point at an item the refresh drops, and dates and numbers on columns and pages
(captures ``pivot_items_gone`` and ``pivot_label_formats``, both platforms)."""

from __future__ import annotations

import ast
import dataclasses
import io
import re

import pytest
from capture import pivot_items_gone, pivot_label_formats

import xlio.edit
from tests.test_pivot_group_changes import _plain
from tests.test_pivot_refresh import CAPTURES, _captured, _rows
from xlio.edit import PivotRefresh


def _renumbered(rows: list[str]) -> list[str]:
    """A custom number format by its code alone: Excel's save gives its id anew."""
    out = []
    for row in rows:
        row = re.sub(r"\b1[67]\d:", "", re.sub(r'numFmtId="1[67]\d"', 'numFmtId="*"', row))
        out.append(row)
    return out


def _texts(rows: list[list[str]], refresh: PivotRefresh) -> PivotRefresh:
    """The refresh with its column fields' items' texts, as the caller gives them: Excel's, from
    the subtotals' labels of the outer column field, in the items' order."""
    cells = {tuple(map(int, r[1].split(","))): ast.literal_eval(r[2]) for r in rows
             if r[0] == "cell" and r[2].startswith("'")}  # fmt: skip
    labels = [v.removesuffix(" Total") for (_, row), v in sorted(cells.items())
              if row == 4 and v.endswith(" Total") and v != "Grand Total"]  # fmt: skip
    fields = [n for n, items in refresh.items.items()
              if n != "Region" and len(items) == len(labels)]  # fmt: skip
    return dataclasses.replace(refresh, item_texts=dict.fromkeys(fields, labels))


_CASES = [(m, c) for m in (pivot_items_gone, pivot_label_formats) for c in m.CASES]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(("suite", "case"), _CASES, ids=[c for _, c in _CASES])
def test_refreshed_as_excel_does(suite, case, platform):
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / f"{suite.SUITE}.tsv", case)
    with xlio.edit.open(io.BytesIO(suite._base(case)), platform=platform) as package:
        package.sheet("Pivot").refresh_pivot("PT", _texts(rows, _captured(rows)))
        out = io.BytesIO()
        package.save_to(out)
    ours = _renumbered(_plain(suite.records(out.getvalue())))
    assert ours == _renumbered(_plain(rows))
