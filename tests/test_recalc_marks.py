"""A blocked dynamic array ``patch`` wrote spills once the cell in its way is cleared.

Capture ``recalc_marks``: on both platforms every case opens with the anchor showing ``#SPILL!``
and spills (1, 2, 3, and ``=H2`` shows 1) when H3 is cleared, marked by ``recalculate=`` or not,
cached as a rich ``#SPILL!`` or a plain ``#VALUE!``, whatever ``calcId`` the file records: Excel
computes these files' dynamic array on opening, so they do not show what the marks change.
"""

from __future__ import annotations

from pathlib import Path

import pytest

pytest.importorskip("openpyxl")
from capture.recalc_marks import COLUMNS, PASSES, REFS, cases

CAPTURES = Path(__file__).with_name("captures")
PLATFORMS = {"mac": CAPTURES / "recalc_marks.tsv", "windows": CAPTURES / "windows/recalc_marks.tsv"}


@pytest.mark.parametrize("platform", list(PLATFORMS))
def test_every_case_spills_once_its_way_is_cleared(platform):
    lines = [
        line.split("\t") for line in PLATFORMS[platform].read_text(encoding="utf-8").splitlines()
    ]
    header = next(line for line in lines if line[0] == "case")
    assert header == COLUMNS
    rows = {(r[0], r[1]): r for r in lines[lines.index(header) + 1 :]}
    assert sorted(rows) == sorted((c, p) for c in cases() for p in PASSES)
    for case in cases():
        assert {rows[case, p][2] for p in PASSES} == {"opened"}
        got = {p: dict(zip(REFS, rows[case, p][4:], strict=True)) for p in PASSES}
        assert got["opened"] == {"H2": "#SPILL!", "H3": "x", "H4": "", "J2": "#SPILL!"}, case
        for p in ("H3 cleared", "calculated"):
            assert got[p] == {"H2": "1", "H3": "2", "H4": "3", "J2": "1"}, (case, p)
