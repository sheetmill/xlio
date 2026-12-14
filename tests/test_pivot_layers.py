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

WINDOWS = CAPTURES / "windows"
DRAWN = xlio.PivotCellRegion.ORDER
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


# The third suite: blank lines, the style's headers off, stripes wider than one line.

from capture.pivot_layers import MORE  # noqa: E402
from capture.pivot_regions import KEPT as KEPT_COPIES  # noqa: E402

_KEPT = {
    "blank_compact": "blank_compact",
    "blank_tabular": "blank_tabular",
    "bands_rows": "subtotals_tabular",
    "flags_off_deep": "subtotals_tabular",
}


def _more_table(name: str, bands: tuple[int, int, int, int] = (1, 1, 1, 1)) -> xlio.PivotTable:
    """The table the case read, as Excel laid it out, with the case's style options."""
    flags = not name.startswith("flags_off")
    if name in _KEPT:
        (table,) = xlio.open(KEPT_COPIES / f"{_KEPT[name]}.xlsx")["Pivot"].pivot_tables
    else:
        data = _probe((FILES / BASES[MORE[name][0]]).read_bytes(), True, True)
        (table,) = xlio.open(io.BytesIO(data))["Pivot"].pivot_tables
    assert table.style is not None
    style = dataclasses.replace(
        table.style, show_row_stripes=True, show_column_stripes=True, show_row_headers=flags,
        show_column_headers=flags, show_last_column=flags,
    )  # fmt: skip
    return dataclasses.replace(table, style=style, _bands=bands)


def _more(name: str) -> list[tuple[str, tuple[int, int], str]]:
    return [(case[len(name) + 1 :], cell, fill)
            for case, cell, fill in _read(f"pivot_layers_more_{name}.tsv")]  # fmt: skip


@pytest.mark.parametrize("name", ["blank_compact", "blank_tabular", "flags_off_deep",
                                  "flags_off_columns"])  # fmt: skip
def test_each_element_alone_covers_the_cells_regions_gives_it(name):
    """Blank lines (stripes and the first column on them as on any line), and the style's row
    and column headers and last column off (subtotal elements kept)."""
    found: dict[str, set[tuple[int, int]]] = defaultdict(set)
    for cell, region in _more_table(name).regions().items():
        for element in region.elements:
            found[element].add(cell)
    shown: dict[str, set[tuple[int, int]]] = defaultdict(set)
    for case, cell, fill in _more(name):
        if not case.startswith("alone_"):
            continue
        assert fill in ("none", case.removeprefix("alone_"))
        if fill != "none":
            shown[fill].add(cell)
    assert {e: found[e] for e in DRAWN} == {e: shown[e] for e in DRAWN}


def test_blank_lines_draw_in_the_same_order():
    stacks: dict[tuple[int, int], tuple[str, ...]] = {
        cell: region.elements for cell, region in _more_table("blank_compact").regions().items()
    }
    tested = {e: k for k, e in enumerate(ORDER)}
    for case, cell, fill in _more("blank_compact"):
        if case.startswith("peel_"):
            kept = [e for e in stacks.get(cell, ()) if tested[e] < len(ORDER) - int(case[-2:])]
            assert (case, cell, fill) == (case, cell, kept[-1] if kept else "none")


_BANDS = {"bands_21": (2, 1), "bands_12": (1, 2), "bands_23": (2, 3), "bands_31": (3, 1),
          "alone_first2": (2, 1), "alone_second2": (1, 2)}  # fmt: skip


@pytest.mark.parametrize("case", list(_BANDS))
def test_row_stripes_band_by_the_style_s_sizes(case):
    a, b = _BANDS[case]
    regions = _more_table("bands_rows", (a, b, 1, 1)).regions()
    listed = {"bands": (1, 2), "alone_first2": (1,), "alone_second2": (2,)}
    shows = listed["bands" if case.startswith("bands") else case]
    names = {1: "firstRowStripe", 2: "secondRowStripe"}
    for name, cell, fill in _more("bands_rows"):
        if name == case:
            stripe = regions[cell].row_stripe if cell in regions else None
            assert (cell, fill) == (cell, names[stripe] if stripe in shows else "none")


@pytest.mark.parametrize("case", list(_BANDS))
def test_column_stripes_band_by_the_sizes_the_workbook_s_style_gives(case):
    """Read through the sheet: the sizes are the workbook's own style's."""
    a, b = _BANDS[case]
    first, second = "firstColumnStripe", "secondColumnStripe"
    kept = {"alone_first2": [first], "alone_second2": [second]}.get(case, [first, second])
    data = _probe((FILES / BASES["columns"]).read_bytes(), True, True, kept=kept,
                  sizes={first: a, second: b})  # fmt: skip
    (table,) = xlio.open(io.BytesIO(data))["Pivot"].pivot_tables
    regions = table.regions()
    names = {1: first, 2: second}
    for name, cell, fill in _more("bands_columns"):
        if name == case:
            stripe = regions[cell].column_stripe if cell in regions else None
            expected = names[stripe] if stripe is not None and names[stripe] in kept else "none"
            assert (cell, fill) == (cell, expected)
