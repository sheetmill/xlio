"""Each pivot table cell's style elements, against Excel for Windows' display (pivot_regions)."""

from __future__ import annotations

import io
from pathlib import Path

import pytest
from capture.pivot_regions import CASES, _base

import xlio
from tests.test_pivot_refresh import CAPTURES

WINDOWS = CAPTURES / "windows" / "pivot_regions.tsv"
MORE = CAPTURES / "windows" / "pivot_regions_more.tsv"
KEPT = Path(__file__).parent / "files" / "pivot_regions"


def _captured(case: str, path: Path = WINDOWS) -> dict[tuple[int, int], str]:
    out = {}
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.startswith("#") or line.startswith("case\t"):
            continue
        name, cell, element = line.split("\t")[:3]
        if name == case and element != "none":
            letters = cell.rstrip("0123456789")
            out[int(cell[len(letters) :]), ord(letters) - ord("A") + 1] = element
    return out


CAPTURED = sorted({line.split("\t")[0] for line in WINDOWS.read_text(encoding="utf-8").splitlines()
                   if line and not line.startswith(("#", "case\t"))} & set(CASES))  # fmt: skip


@pytest.mark.parametrize("case", CAPTURED)
def test_the_top_element_of_each_cell_is_the_one_excel_draws(case):
    table = xlio.open(io.BytesIO(_base(case)))["Pivot"].pivot_tables[0]
    found = {cell: region.elements[-1] for cell, region in table.regions().items()}
    assert found == _captured(case)


LAID = sorted({line.split("\t")[0] for line in MORE.read_text(encoding="utf-8").splitlines()
               if line and not line.startswith(("#", "case\t"))})  # fmt: skip


@pytest.mark.parametrize("case", LAID)
def test_the_top_element_of_each_cell_excel_laid_out_is_the_one_it_draws(case):
    """Blank lines, the style's headers and last column off, page fields wrapped, field headers
    off, subtotal lines at three depths: each read from the copy Excel saved after laying it
    out, against the fills it displayed (pivot_regions_more)."""
    table = xlio.open(KEPT / f"{case}.xlsx")["Pivot"].pivot_tables[0]
    found = {cell: region.elements[-1] for cell, region in table.regions().items()}
    assert found == _captured(case, MORE)


def test_a_region_names_its_lines_and_stripes():
    table = xlio.open(io.BytesIO(_base("compact_stripes")))["Pivot"].pivot_tables[0]
    found = table.regions()
    top = int(table.location.ref.split(":")[0][1:])
    first = top + table.location.first_data_row
    assert found[1, 1] == xlio.PivotCellRegion(("pageFieldLabels",))
    assert (found[top, 1].row_line, found[top, 1].column_line) == (None, None)
    assert found[top, 2].column_line == 0
    label = found[first, 1]
    assert (label.row_line, label.column_line, label.row_stripe) == (0, None, 1)
    value = found[first + 1, 3]
    assert (value.row_line, value.column_line) == (1, 1)
    assert (value.row_stripe, value.column_stripe) == (2, 2)  # both shown
    assert (value.elements[0], value.elements[-1]) == ("wholeTable", "secondRowStripe")


def test_every_cell_of_the_location_has_a_region():
    table = xlio.open(io.BytesIO(_base("tabular")))["Pivot"].pivot_tables[0]
    found = table.regions()
    assert table.location.ref == "A3:E17"
    assert {(r, c) for r in range(3, 18) for c in range(1, 6)} <= set(found)
    assert all(found[r, c].elements[0] == "wholeTable" for r in range(3, 18) for c in range(1, 6))
