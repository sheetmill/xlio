"""Every style element of each pivot table cell and their order, against Excel for Windows.

Capture ``pivot_layers``: a style whose elements each set a fill of their own, listing one element
alone case by case (each element's extent), and peeled from the top of the order tested case by
case, so that each cell shows the highest element still listed (``capture/pivot_layers.py``).
"""

from __future__ import annotations

import dataclasses
import io
from collections import defaultdict

import pytest
from capture.pivot_layers import ORDER, TABLES
from capture.pivot_regions import BASES, FILES, _probe

import xlio
from tests.test_pivot_refresh import CAPTURES
from xlio._pivot_regions import ORDER as DRAWN

WINDOWS = CAPTURES / "windows"
KEPT = FILES / "pivot_regions" / "subtotals_tabular.xlsx"  # the same layout, saved by Excel


def _table(name: str) -> xlio.PivotTable:
    if name == "deep_tabular":
        (table,) = xlio.open(KEPT)["Pivot"].pivot_tables
        assert table.style is not None
        style = dataclasses.replace(table.style, show_column_stripes=True)  # as the cases show
        return dataclasses.replace(table, style=style)
    data = _probe((FILES / BASES[TABLES[name][0]]).read_bytes(), True, True)
    (table,) = xlio.open(io.BytesIO(data))["Pivot"].pivot_tables
    return table


def _read(path: str) -> list[tuple[str, tuple[int, int], str]]:
    out = []
    for line in (WINDOWS / path).read_text(encoding="utf-8").splitlines():
        if line.startswith(("#", "case\t")):
            continue
        case, cell, fill = line.split("\t")[:3]
        letters = cell.rstrip("0123456789")
        out.append((case, (int(cell[len(letters) :]), ord(letters) - ord("A") + 1), fill))
    return out


def _stacks(name: str) -> dict[tuple[int, int], tuple[str, ...]]:
    """Each cell's elements, each where it shows alone, in the order drawn."""
    rank = {e: k for k, e in enumerate(DRAWN)}
    found: dict[tuple[int, int], set[str]] = defaultdict(set)
    for case, cell, fill in _read(f"pivot_layers_alone_{name}.tsv"):
        assert fill in ("none", case.split("_alone_")[1])  # its own fill, or none
        if fill != "none":
            found[cell].add(fill)
    return {c: tuple(sorted(es, key=rank.__getitem__)) for c, es in found.items()}


def test_the_order_drawn_is_the_one_tested_but_for_the_first_column_and_header_row():
    swapped = list(ORDER)
    k = swapped.index("headerRow")
    swapped[k], swapped[k + 1] = swapped[k + 1], swapped[k]
    assert tuple(swapped) == DRAWN


@pytest.mark.parametrize("name", list(TABLES))
def test_each_cell_holds_every_element_excel_applies_to_it(name):
    found = {cell: region.elements for cell, region in _table(name).regions().items()}
    assert found == _stacks(name)


@pytest.mark.parametrize("name", list(TABLES))
def test_excel_draws_the_highest_element_of_each_cell_in_the_order_drawn(name):
    """In each peeled case, each cell shows the last of its elements still listed."""
    stacks = _stacks(name)
    tested = {e: k for k, e in enumerate(ORDER)}
    for case, cell, fill in _read(f"pivot_layers_{name}.tsv"):
        listed = len(ORDER) - int(case[-2:])
        kept = [e for e in stacks.get(cell, ()) if tested[e] < listed]
        assert (case, cell, fill) == (case, cell, kept[-1] if kept else "none")
