"""Calculated fields and items added, changed and deleted, as Excel's dialogs do it (capture
``pivot_calc_edits``, Excel for Windows)."""

from __future__ import annotations

import dataclasses
import io

import pytest
from capture import pivot_calc_edits

import xlio
from tests.test_pivot_slicer_edits import COPY, PT, _compared, _excel, _package

TWICE, LESS = {"Twice": "=Amount*2"}, {"Less": "Amount-Code"}
FIELDS: dict[str, dict[str, str]] = {
    "field_add": TWICE, "field_add_columns": TWICE, "field_add_second": {**TWICE, **LESS},
    "field_change": {"twice": "=Amount*3"}, "field_delete": {}, "field_delete_first": LESS,
    "field_add_shared": TWICE, "field_delete_shared": {},
}  # fmt: skip
"""Every calculated field after the edit."""
ADDED = {"field_add": 5, "field_add_columns": 5, "field_add_second": 6, "field_add_shared": 5}
"""The field an edit adds to the values of its table, by index."""
ITEMS = [c for c in pivot_calc_edits.CASES if c not in FIELDS]


def _made(case: str, data: bytes, refreshes) -> bytes:
    if case in ITEMS:
        return _package(data, lambda p: p.book.set_calculated_items(refreshes))
    added = {PT: [xlio.DataField("", ADDED[case], "sum")]} if case in ADDED else None
    return _package(data, lambda p: p.book.set_calculated_fields(
        FIELDS[case], refreshes, added_values=added))  # fmt: skip


@pytest.mark.parametrize("case", pivot_calc_edits.CASES)
def test_edited_as_excel_edits_them(case):
    data, rows, refreshes = _excel(case, pivot_calc_edits)
    made = _made(case, data, refreshes)
    assert _compared(pivot_calc_edits.records(made)) == _compared(rows)


@pytest.mark.parametrize(
    ("fields", "match"),
    [({"Amount": "Code"}, "as a field is"), ({"": "Code"}, "need a name and a formula"),
     ({"X": "="}, "need a name and a formula"), ({"X": "1", "x": "2"}, "no two one name")],
)  # fmt: skip
def test_fields_refused(fields, match):
    data, _, refreshes = _excel("field_add", pivot_calc_edits)
    with pytest.raises(ValueError, match=match):
        _package(data, lambda p: p.book.set_calculated_fields(fields, refreshes))


def test_every_table_of_the_cache_is_needed():
    data, _, refreshes = _excel("item_add_shared", pivot_calc_edits)
    one = {PT: refreshes[PT]}
    for change in (lambda p: p.book.set_calculated_items(one),
                   lambda p: p.book.set_calculated_fields({}, one)):  # fmt: skip
        with pytest.raises(ValueError, match="on sheet 'Pivot \\(2\\)' is on the pivot cache"):
            _package(data, change)
    with pytest.raises(ValueError, match="no refresh"):
        _package(data, lambda p: p.book.set_calculated_items({}))
    bare = dataclasses.replace(refreshes[COPY], calculated_items=())
    with pytest.raises(ValueError, match="different calculated items"):
        _package(data, lambda p: p.book.set_calculated_items({**one, COPY: bare}))


def test_a_table_built_with_calculated_items():
    """As the same table given them by Excel's dialog: its items, its lines, its cells."""
    data, _, refreshes = _excel("item_add_second", pivot_calc_edits)
    made = _package(data, lambda p: p.sheet("Pivot").add_pivot_table(
        f"Data!{pivot_calc_edits.slicers.REF}", refreshes[PT], row=3, column=8,
        rows=["Region"], values=[("Amount", "sum")], name="New"))  # fmt: skip
    edited = _package(data, lambda p: p.book.set_calculated_items(refreshes))
    tables = []
    for workbook, name in ((made, "New"), (edited, "PT")):
        with xlio.open(io.BytesIO(workbook)) as book:
            tables.append(next(t for t in book["Pivot"].pivot_tables if t.name == name))
    built, excels = tables
    assert [(c.name, c.formula) for c in built.calculated_items] == [
        ("EW", "Region[East]+Region[West]"), ("Half", "Region[South]/2")]  # fmt: skip
    assert built.calculated_items == excels.calculated_items
    assert built.fields[0].items == excels.fields[0].items
    assert built.row_items == excels.row_items
    assert built.cache.fields[0].items == excels.cache.fields[0].items
