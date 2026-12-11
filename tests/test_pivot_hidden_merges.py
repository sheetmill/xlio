"""Merged labels, with the field headers shown and hidden, and the compact indent's range
(capture ``pivot_hidden_merges``)."""

from __future__ import annotations

import io

import pytest
from capture import pivot_hidden_merges as suite

import xlio
import xlio.edit
from tests.test_pivot_group_changes import _plain
from tests.test_pivot_refresh import CAPTURES, _rows
from tests.test_pivot_table_options import _given


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(suite.CASES))
def test_merged_labels_and_indents(case, platform):
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / f"{suite.SUITE}.tsv", case)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(suite._base(case)), platform=platform) as package:
        sheet = package.sheet("Pivot")
        if "showHeaders" in suite.CASES[case][3]:
            with pytest.raises(ValueError, match="labels merged and its field headers hidden"):
                sheet.refresh_pivot("PT", _given(rows))
            return
        sheet.refresh_pivot("PT", _given(rows))
        package.save_to(out)
    assert _plain(suite.records(out.getvalue())) == _plain(rows)


@pytest.mark.parametrize(
    ("case", "characters"),
    [("indent_absent", 2), ("indent_0", 1), ("indent_126", 127), ("indent_127", 0)],
)
def test_the_compact_indent_in_characters(case, characters):
    """As its labels have it once refreshed: 127 in the file is none."""
    with xlio.open(io.BytesIO(suite._base(case))) as book:
        assert book["Pivot"].pivot_tables[0].compact_indent == characters
    rows = _rows(CAPTURES / "windows" / f"{suite.SUITE}.tsv", case)
    product = next("\t".join(map(str, r)) for r in rows if r[0] == "cell" and r[1] == "1,6")
    assert (f'indent="{characters}"' in product) is (characters > 0)
