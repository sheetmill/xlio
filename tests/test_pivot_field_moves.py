"""Fields moved, taken off and put back by ``set_pivot_table`` (capture ``pivot_field_moves``)."""

from __future__ import annotations

import dataclasses
import functools
import io
import re
import xml.etree.ElementTree as ET

import pytest
from capture import pivot_field_moves as suite

import xlio
import xlio.edit
from tests.test_pivot_changes import _alike, _table
from tests.test_pivot_refresh import CAPTURES, _refresh_of, _rows
from tests.test_pivot_slicers import _value
from xlio._clear import parse_box
from xlio._pivot import read_cache, read_records
from xlio.edit import PivotRefresh


@functools.cache
def _excel(case: str, name: str = suite.SUITE) -> dict[int, list[list[str]]]:
    """Excel's records after each step of a case."""
    out: dict[int, list[list[str]]] = {}
    for row in _rows(CAPTURES / "windows" / f"{name}.tsv", case):
        n, kind = row[0].split(":")
        out.setdefault(int(n), []).append([kind, *row[1:]])
    return out


def _refresh(data: bytes, rows: list[list[str]]) -> PivotRefresh:
    """What the computation gives for the table as Excel left it, over the cache it left."""
    parts = {r[1]: r[2][r[2].index("<", 1) :].encode() for r in rows if r[0] == "part"}
    (cache,) = [read_cache(ET.fromstring(x), "", None) for n, x in parts.items() if "Defin" in n]
    (records,) = [x for n, x in parts.items() if "Records" in n]
    held = list(read_records(io.BytesIO(records), "", cache.fields, 1 << 20))
    cells = {}
    for kind, at, *rest in rows:
        if kind == "cell":
            column, row = map(int, at.split("!")[1].split(","))
            cells[row, column] = _value(rest[0])
    with xlio.open(io.BytesIO(data)) as book:
        driven = {c.source_name for c in book.slicer_caches}
    return _refresh_of(_table(rows), held, cells, driven)


def _texts(refresh: PivotRefresh) -> PivotRefresh:
    """With each item's text, as a caller gives them."""
    texts = {n: [f"{i.value:g}" if isinstance(i.value, float) else str(i.value) for i in items]
             for n, items in refresh.items.items()}  # fmt: skip
    return dataclasses.replace(refresh, item_texts=texts)


def _given(held: xlio.PivotTable, after: xlio.PivotTable) -> xlio.PivotTable:
    """The definition a caller gives: the table held, with what the step changed.

    Its fields' axes, data fields and several chosen items are left to follow.
    """
    fields = tuple(
        dataclasses.replace(f, axis=h.axis, data_field=h.data_field,
                            multiple_items=h.multiple_items, items=h.items)
        for h, f in zip(held.fields, after.fields, strict=True))  # fmt: skip
    return dataclasses.replace(after, cache=held.cache, unparsed=held.unparsed,
                               formats=held.formats, fields=fields,
                               calculated_items=held.calculated_items)  # fmt: skip


def stepped(data: bytes, rows: list[list[str]], refreshed: bool) -> bytes:
    """``data`` after a step: the table changed to what Excel's records say, or refreshed."""
    key, refresh = ("Pivot", "PT"), _texts(_refresh(data, rows))
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        if refreshed:
            package.sheet("Pivot").refresh_pivot("PT", refresh)
        else:
            (held,) = xlio.open(io.BytesIO(data))["Pivot"].pivot_tables
            package.book.set_pivot_table(key, _given(held, _table(rows)), {key: refresh})
        package.save_to(out)
    return out.getvalue()


@pytest.mark.parametrize("case", list(suite.CASES))
def test_fields_moved_as_excel_moves_them(case):
    layout, steps = suite.CASES[case]
    data = (suite.FILES / f"{layout}.xlsx").read_bytes()
    for n, step in enumerate(steps, 1):
        rows = _excel(case)[n]
        if step["op"] == "clear":  # a cell of the sheet's, not the table's
            data = _cleared(data, str(step["range"]).split("!")[1])
            continue
        data = stepped(data, rows, step["op"] == "refresh_pivot")
        ours, excel = (_compared(r) for r in (suite.records(data), rows))
        assert (n, ours) == (n, excel)


def _cleared(data: bytes, ref: str) -> bytes:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        box = parse_box(ref)
        assert box is not None
        package.sheet("Pivot").clear(*box[:2])
        package.save_to(out)
    return out.getvalue()


def _compared(rows: list[list[str]]) -> list[str]:
    """As ``pivot_changes``' records, without who refreshed the cache and when."""
    stamps = r' (?:refreshedDate|refreshedBy|refreshedVersion|updatedVersion)="[^"]*"'
    number = r' pivotCacheId="[^"]*"'  # drawn at random where a slicer is added
    return [re.sub(f"{stamps}|{number}", "", row) for row in _alike(rows, "")]


@pytest.mark.parametrize("case", list(suite.CASES))
def test_the_formats_a_change_drops_are_told(case):
    """As many as Excel's table holds no more, and nothing written."""
    layout, _ = suite.CASES[case]
    data = (suite.FILES / f"{layout}.xlsx").read_bytes()
    with xlio.open(io.BytesIO(data)) as book:
        (held,) = book["Pivot"].pivot_tables
        before = book.parts.read(held.part).count(b"<format ")
    rows = _excel(case)[1]
    after = next(r[2] for r in rows if "pivotTables/" in r[1]).count("<format ")
    with xlio.edit.open(io.BytesIO(data)) as package:
        told = package.book.pivot_formats_dropped(("pivot", "pt"), _given(held, _table(rows)))
        assert not package.sheet("Pivot")._pivot_steps
    assert len(told.get(("Pivot", "PT"), ())) == before - after


def test_a_dropped_format_names_its_fields():
    data = (suite.FILES / "two.xlsx").read_bytes()
    (held,) = xlio.open(io.BytesIO(data))["Pivot"].pivot_tables
    wanted = dataclasses.replace(held, row_fields=(0,))  # Product off the table
    with xlio.edit.open(io.BytesIO(data)) as package:
        ((key, told),) = package.book.pivot_formats_dropped(("Pivot", "PT"), wanted).items()
    assert key == ("Pivot", "PT")
    assert told
    assert all("Product" in fields for fields in told)
    assert {name for fields in told for name in fields} <= {f.name for f in held.fields} | {
        "Values"
    }
