"""Each pivot table cell's style elements, against Excel for Windows' display (pivot_regions)."""

from __future__ import annotations

import io
from pathlib import Path

import pytest
from capture.pivot_regions import CASES, _base

import xlio
from tests.test_pivot_refresh import CAPTURES
from tests.watchdog import bounded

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
    assert found[1, 1] == xlio.PivotCellRegion(("wholeTable", "pageFieldLabels"))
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


def _located(ref: bytes, first_data_row: bytes = b"2") -> bytes:
    """The compact case with its location's range and data row offset written as given."""
    import re
    import zipfile

    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(_base("compact"))) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename.startswith("xl/pivotTables/pivotTable"):
                body = re.sub(rb'(<location ref=")[^"]*(")', rb"\g<1>" + ref + rb"\2", body)
                body = re.sub(rb'(firstDataRow=")\d+(")', rb"\g<1>" + first_data_row + rb"\2",
                              body)  # fmt: skip
            dst.writestr(info, body)
    return out.getvalue()


@bounded(limit=512 * 2**20, seconds=20)
def test_a_location_past_its_lines_is_mapped_only_as_far_as_they_reach():
    """A1:XFD1048576 declared for a table of 15 rows and 4 columns: the location's cells past
    them are left out, so the map stays the size of the stored table."""
    (table,) = xlio.open(io.BytesIO(_located(b"A3:XFD1048576")))["Pivot"].pivot_tables
    found = table.regions()
    assert max(r for r, _ in found) == 17
    assert max(c for _, c in found) == 4


def test_header_offsets_past_the_location_are_refused():
    (table,) = xlio.open(io.BytesIO(_located(b"A3:D17", b"999999")))["Pivot"].pivot_tables
    with pytest.raises(ValueError, match="header offsets lie past its location"):
        table.regions()
