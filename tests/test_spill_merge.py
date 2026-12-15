"""A merge over a dynamic array's spill, or over an array formula, against Excel (spill_merge).

``tests/files/spill_merge/base.xlsx`` is the base of ``capture/spill_merge.py`` as Excel for Windows
computed and saved it. Each case merges one range of it with ``xlio.edit`` and must write what Excel
wrote, on both platforms, but the formulas that read the spill: Excel recalculates them, and xlio
computes nothing (``docs/writing.md``), so their cells (N3, N4) and their rich values are left out.
"""

from __future__ import annotations

import io
import re
from pathlib import Path

import pytest
from capture.spill_merge import CASES, records

import xlio.edit
from tests.test_pivot_refresh import CAPTURES
from xlio._layout import parse_range

BASE = Path(__file__).parent / "files" / "spill_merge" / "base.xlsx"
PLATFORMS = {"windows": CAPTURES / "windows" / "spill_merge.tsv",
             "mac": CAPTURES / "spill_merge.tsv"}  # fmt: skip
_COMPUTED = {"N3", "N4"}  # Excel's recalculation of the formulas reading the spill


def _kept(rows: list[list[str]]) -> list[list[str]]:
    """Without the recalculated cells and their rich values, ``<f>``'s attributes in one order
    (xlio writes ``aca`` after ``ref``, Excel before it: the same element)."""
    return [[*r[:2], _f_sorted(r[2])] if len(r) > 2 else r for r in rows
            if not (r[0] == "cell" and r[1] in _COMPUTED)
            and not (r[0].startswith("rich") and r[1] != "0")]  # fmt: skip


def _f_sorted(xml: str) -> str:
    return re.sub(r"<f( [^>]*)>", lambda m: "<f " + " ".join(sorted(m[1].split())) + ">", xml)


def _excel(platform: str) -> dict[str, list[list[str]]]:
    out: dict[str, list[list[str]]] = {}
    for line in PLATFORMS[platform].read_text(encoding="utf-8").splitlines():
        if line.startswith(("#", "case\t")):
            continue
        case, kind, index, xml = line.split("\t")[:4]
        out.setdefault(case, []).append([kind, index, xml])
    return out


def _ours(ref: str) -> list[list[str]]:
    out = io.BytesIO()
    with xlio.edit.open(BASE) as package:
        if ref:
            package.sheet("Data").merge(*parse_range(ref))
        try:
            package.save_to(out)
        except ValueError:
            return [["refused"]]
    return records(out.getvalue())


@pytest.mark.parametrize("platform", list(PLATFORMS))
@pytest.mark.parametrize("case", list(CASES))
def test_a_merge_over_an_array_is_written_as_excel_writes_it(case, platform):
    """The anchor keeps its formula as a one-cell dynamic array showing #SPILL!, marked for
    Excel to recalculate, its spilled cells emptied; the formula moves to an empty top-left cell
    of a merge that covers its anchor; a merge over an array formula entered as such is refused,
    as Excel refuses it, but where the array is one cell at the merge's top left."""
    excel = _excel(platform)[case]
    if excel[0][0] == "refused":
        assert _ours(CASES[case]) == [["refused"]]
    else:
        assert _kept(_ours(CASES[case])) == _kept(excel)


def test_a_merge_whose_top_left_holds_content_over_an_anchor_is_refused():
    """Excel keeps the top-left cell's content: what becomes of the formula was not captured."""
    held = io.BytesIO()
    with xlio.edit.open(BASE) as package:
        package.sheet("Data").set(2, 11, 5)  # K2
        package.save_to(held)
    with xlio.edit.open(io.BytesIO(held.getvalue())) as package:
        package.sheet("Data").merge(2, 11, 2, 12)  # K2:L2, the anchor L2 not at its top left
        with pytest.raises(ValueError, match="anchor whose top-left cell, K2, holds content"):
            package.save_to(io.BytesIO())


def test_a_merge_over_a_dynamic_array_whose_cell_the_edit_also_sets_is_refused():
    with xlio.edit.open(BASE) as package:
        sheet = package.sheet("Data")
        sheet.set(2, 11, 5)  # K2, in this edit
        sheet.merge(2, 11, 2, 12)
        with pytest.raises(ValueError, match="whose cell K2 this edit also sets"):
            package.save_to(io.BytesIO())
