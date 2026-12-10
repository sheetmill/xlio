"""Column fields that repeat their item labels, refreshed (capture ``pivot_repeat_columns``)."""

from __future__ import annotations

import io

import pytest
from capture import pivot_repeat_columns as suite

import xlio.edit
from tests.test_pivot_group_changes import _plain
from tests.test_pivot_no_style import given
from tests.test_pivot_refresh import CAPTURES, _rows


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(suite.CASES))
def test_column_labels_repeat_over_their_blocks(case, platform):
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / f"{suite.SUITE}.tsv", case)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(suite._base(case)), platform=platform) as package:
        package.sheet("Pivot").refresh_pivot("PT", given([r for r in rows if r[0] != "merge"]))
        package.save_to(out)
    assert _plain(suite.records(out.getvalue())) == _plain(rows)
