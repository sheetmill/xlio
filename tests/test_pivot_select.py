"""The areas of a rule over selected cells, as Excel's dialog writes them.

Captures ``pivot_conditions_selected_1`` to ``_4`` and ``pivot_conditions_made``.
"""

from __future__ import annotations

import re

import pytest
from capture import pivot_conditions, pivot_conditions_selected

import xlio
from tests.test_pivot_refresh import CAPTURES, _rows
from xlio._clear import parse_box
from xlio._pivot_select import areas, shape

_PARTS = {n: k for k, names in pivot_conditions_selected.PARTS.items() for n in names
          if n in pivot_conditions_selected.SELECTED}  # fmt: skip
_BY_FORMULA = ["B6:C6", "B10:B12", "C6:C7"]


def _held(suite: str, case: str) -> dict[int, list[str]]:
    """Excel's records by their rule's priority: a rule of the sheet's own has none."""
    found = {}
    for row in _rows(CAPTURES / "windows" / f"{suite}.tsv", case):
        if row[0] == "part" and "pivotTables/" in row[1]:
            for record in re.findall(r"<conditionalFormat\b.*?</conditionalFormat>", row[2]):
                number = re.search(r'priority="(\d+)"', record)
                assert number is not None
                found[int(number[1])] = re.findall(
                    r"<pivotArea\b[^>]*/>|<pivotArea\b.*?</pivotArea>", record)  # fmt: skip
    return found


def _ours(path, cells: str) -> list[str] | None:
    box = parse_box(cells)
    assert box is not None
    with xlio.open(path) as book:
        shapes = [s for t in book["Pivot"].pivot_tables if (s := shape(t)) is not None]
    found = [a for s in shapes if (a := areas(s, box)) is not None]
    assert len(found) < 2
    return [a.decode() for a in found[0]] if found else None


@pytest.mark.parametrize("name", list(_PARTS))
def test_the_areas_of_selected_cells_as_the_dialog_writes_them(name):
    suite = pivot_conditions_selected
    held = _held(f"{suite.SUITE}_{_PARTS[name]}", name)
    cells = suite.SELECTED[name].split() or _BY_FORMULA
    for k, selected in enumerate(cells):  # each rule added first moves the others down
        ours = _ours(suite.FILES / f"{name}.xlsx", selected)
        assert (selected, ours) == (selected, held.get(len(cells) - k))


@pytest.mark.parametrize("name", list(pivot_conditions.LAYOUTS))
def test_the_areas_of_the_first_captured_selections(name):
    held = _held(f"{pivot_conditions.SUITE}_made", name)
    rules = pivot_conditions.LAYOUTS[name][1]
    for k, (selected, scope, _) in enumerate(rules):
        if scope == "selection":
            ours = _ours(pivot_conditions.FILES / f"{name}.xlsx", selected)
            assert (selected, ours) == (selected, held.get(len(rules) - k))
