"""A new pivot table on the cache of one that exists (capture ``pivot_join``)."""

from __future__ import annotations

import dataclasses
import io
import xml.etree.ElementTree as ET

import pytest
from capture import pivot_join as suite

import xlio
import xlio.edit
from tests.test_pivot_field_moves import _texts
from tests.test_pivot_refresh import CAPTURES, _refresh_of, _rows
from tests.test_pivot_slicers import _value
from xlio._pivot import read_cache, read_pivot_table, read_records
from xlio.edit import PivotRefresh

VALUES = [("Amount", "sum")]


def _built(data: bytes, refresh: PivotRefresh, **settings) -> tuple[xlio.Workbook, bytes]:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        package.sheet("Pivot").add_pivot_table(
            f"Data!{suite._RANGE}", refresh,
            share_cache_with=("Pivot", "PT"), row=40, column=1, values=VALUES,
            name="Second", **settings,
        )  # fmt: skip
        package.save_to(out)
    return xlio.open(out), out.getvalue()


def _twice(name: str = "same_fields") -> tuple[bytes, PivotRefresh, xlio.PivotTable]:
    """A kept workbook, and its own table's refresh to build the same again with."""
    data = (suite.FILES / f"{name}.xlsx").read_bytes()
    with xlio.open(io.BytesIO(data)) as book:
        (table,) = book["Pivot"].pivot_tables
        cells = {(c.row, c.column): c.value for c in book["Pivot"].cells()}
        refresh = _texts(_refresh_of(table, list(table.cache.records()), cells))
    return data, refresh, table


AXES = {"rows": ["Region", "Product"], "columns": ["Channel"]}


def test_two_tables_on_one_cache():
    """One cache as it was, and the second table's cells the first one's."""
    data, refresh, held = _twice()
    book, _ = _built(data, refresh, **AXES)
    first, second = book["Pivot"].pivot_tables
    assert first.cache.part == second.cache.part
    with xlio.open(io.BytesIO(data)) as before:
        for part in (first.cache.part, first.part):
            assert book.parts.read(part) == before.parts.read(part)
    assert [f.items for f in second.fields] == [f.items for f in held.fields]


@pytest.mark.parametrize(
    ("change", "match"),
    [
        (lambda r: dataclasses.replace(r, source={
            **r.source, "Amount": [1.5, *list(r.source["Amount"])[1:]]}), "source changed since"),
        (lambda r: dataclasses.replace(r, groups={"Size": xlio.FieldGroup(
            None, 3, xlio.GroupRange())}), "'Size' grouped otherwise"),
        (lambda r: dataclasses.replace(r, calculated_items=(
            xlio.CalculatedItem(1, "Both", "x"),)), "calculated items are not"),
    ],
)  # fmt: skip
def test_a_table_that_contradicts_the_cache_is_refused(change, match):
    data, refresh, _ = _twice()
    with xlio.edit.open(io.BytesIO(data)) as package:
        with pytest.raises(ValueError, match=match):
            package.sheet("Pivot").add_pivot_table(
                f"Data!{suite._RANGE}", change(refresh),
                share_cache_with=("Pivot", "PT"), row=40, column=1,
                values=VALUES, **AXES,
            )  # fmt: skip
        assert not package.sheet("Pivot")._pivot_adds


def test_a_table_joins_one_added_before_the_save():
    data, refresh, _ = _twice()
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        source = f"Data!{suite._RANGE}"
        package.sheet("Pivot").add_pivot_table(
            source, refresh, row=40, column=1, values=VALUES, name="Second", **AXES)  # fmt: skip
        package.sheet("Pivot").add_pivot_table(
            source, refresh,
            share_cache_with=("Pivot", "Second"), row=80, column=1, values=VALUES, name="Third",
            **AXES,
        )  # fmt: skip
        package.save_to(out)
    with xlio.open(out) as book:
        parts = {t.name: t.cache.part for t in book["Pivot"].pivot_tables}
    assert parts["PT"] != parts["Second"] == parts["Third"]


@pytest.mark.parametrize("on", [None, False, True])
def test_auto_refresh_is_the_shared_caches(on):
    """The cache kept here has it off: another value is refused, none is the cache's."""
    data, refresh, held = _twice()
    assert not held.cache.auto_refresh
    if on:
        with pytest.raises(ValueError, match="whose Auto Refresh is off"):
            _built(data, refresh, auto_refresh=on, **AXES)
        return
    book, _ = _built(data, refresh, auto_refresh=on, **AXES)
    assert [t.cache.auto_refresh for t in book["Pivot"].pivot_tables] == [False, False]


def _second(case: str) -> tuple[xlio.PivotTable, PivotRefresh, xlio.PivotCache]:
    """Excel's second table, its refresh, and the cache it left."""
    rows = _rows(CAPTURES / "windows" / f"{suite.SUITE}.tsv", case)
    parts = {r[1]: r[2][r[2].index("<", 1) :].encode() for r in rows if r[0] == "part"}
    (cache,) = [read_cache(ET.fromstring(x), "", None) for n, x in parts.items() if "Defin" in n]
    (records,) = [x for n, x in parts.items() if "Records" in n]
    held = list(read_records(io.BytesIO(records), "", cache.fields, 1 << 20))
    tables = [read_pivot_table(ET.fromstring(x), "", cache)
              for n, x in parts.items() if "/pivotTable" in n]  # fmt: skip
    (table,) = [t for t in tables if t.name != "PT"]
    cells = {}
    for kind, at, *rest in rows:
        if kind == "cell" and at.startswith("Pivot2!"):
            column, row = map(int, at.split("!")[1].split(","))
            cells[row, column] = _value(rest[0])
    return table, _texts(_refresh_of(table, held, cells)), cache


@pytest.mark.parametrize("case", list(suite.CASES))
def test_a_second_table_as_excel_makes_it(case):
    """The cache, and each field of the second table, as Excel writes them."""
    table, refresh, cache = _second(case)
    names = [f.name for f in table.fields]
    data = (suite.FILES / f"{case}.xlsx").read_bytes()
    book, _ = _built(data, refresh, rows=[names[k] for k in table.row_fields],
                     columns=[names[k] for k in table.column_fields])  # fmt: skip
    (ours,) = [t for t in book["Pivot"].pivot_tables if t.name == "Second"]
    assert ours.cache.fields == cache.fields
    assert ours.cache.refreshed_version == cache.refreshed_version
    assert ours.fields == table.fields
    assert (ours.row_items, ours.column_items) == (table.row_items, table.column_items)
