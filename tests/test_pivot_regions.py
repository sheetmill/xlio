"""Each pivot table cell's style elements, against Excel for Windows' display (pivot_regions)."""

from __future__ import annotations

import io

import pytest
from capture.pivot_regions import CASES, _base

import xlio
from tests.test_pivot_refresh import CAPTURES

WINDOWS = CAPTURES / "windows" / "pivot_regions.tsv"


def _captured(case: str) -> dict[tuple[int, int], str]:
    out = {}
    for line in WINDOWS.read_text(encoding="utf-8").splitlines():
        if line.startswith("#") or line.startswith("case\t"):
            continue
        name, cell, element = line.split("\t")[:3]
        if name == case and element != "none":
            out[int(cell[1:]), ord(cell[0]) - ord("A") + 1] = element
    return out


CAPTURED = sorted({line.split("\t")[0] for line in WINDOWS.read_text(encoding="utf-8").splitlines()
                   if line and not line.startswith(("#", "case\t"))} & set(CASES))  # fmt: skip


@pytest.mark.parametrize("case", CAPTURED)
def test_the_top_element_of_each_cell_is_the_one_excel_draws(case):
    from xlio._pivot_regions import regions

    table = xlio.open(io.BytesIO(_base(case)))["Pivot"].pivot_tables[0]
    found = {cell: stack[-1] for cell, stack in regions(table).items()}
    assert found == _captured(case)
