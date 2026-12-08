"""Reading pivot tables: ``Sheet.pivot_tables``, on Excel's own pivot (``pivot_base``)."""

from __future__ import annotations

import datetime
import io
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from capture import pivot_load

import xlio
from xlio import ErrorCode
from xlio._pivot import read_cache

BASE = Path(__file__).parent / "files" / "excel" / "pivot_base.xlsx"
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _table(data: bytes | Path = BASE) -> xlio.PivotTable:
    source = io.BytesIO(data) if isinstance(data, bytes) else data
    with xlio.open(source) as book:
        assert book["Data"].pivot_tables == ()
        (table,) = book["Pivot"].pivot_tables
        return table


def test_excels_pivot_reads_as_stored():
    table = _table()
    assert table.name == "PivotTable1"
    assert table.location == xlio.PivotLocation("A3:B7", 1, 1, 1)
    assert [f.name for f in table.fields] == ["Region", "Item", "Amount"]
    region = table.fields[0]
    assert region.axis == "axisRow"
    assert region.subtotals == ("default",)
    assert [(i.type, i.index, i.value) for i in region.items] == [
        ("data", 0, "East"), ("data", 2, "North"), ("data", 1, "West"), ("default", None, None),
    ]  # fmt: skip
    assert table.fields[2].data_field
    assert table.fields[2].axis is None
    assert table.row_fields == (0,)
    assert table.column_fields == ()
    assert table.data_fields == (xlio.DataField("Sum of Amount", 2, "sum", "normal", 0, 0),)
    assert [(line.type, line.members) for line in table.row_items] == [
        ("data", (0,)), ("data", (1,)), ("data", (2,)), ("grand", (0,)),
    ]  # fmt: skip
    assert table.column_items == (xlio.PivotLine("data", 0, ()),)
    assert table.style is not None
    assert table.style.name == "PivotStyleLight16"
    assert [u.path for u in table.unparsed] == ["pivotTableDefinition/extLst"]


def test_the_cache_and_its_id():
    cache = _table().cache
    assert cache.id == 3
    assert cache.source == xlio.PivotSource("worksheet", "Data", "A1:C7")
    assert cache.fields[0].items == ("East", "West", "North")
    assert cache.fields[1].items == ()
    assert cache.record_count == 6
    assert not cache.refresh_on_load
    assert cache.save_data
    assert cache.part == "xl/pivotCache/pivotCacheDefinition1.xml"


def test_the_workbooks_pivot_caches_are_modeled():
    with xlio.open(BASE) as book:
        assert "workbook/pivotCaches" not in [u.path for u in book.unparsed]


def test_refresh_on_load_and_save_data():
    data = pivot_load.variant(BASE.read_bytes(), ("no records", "flag"))
    cache = _table(data).cache
    assert cache.refresh_on_load
    assert not cache.save_data


def test_every_kind_of_cache_value():
    root = ET.fromstring(
        f'<pivotCacheDefinition xmlns="{MAIN}"><cacheFields count="1">'
        '<cacheField name="v"><sharedItems><s v="a"/><n v="2.5"/><b v="1"/>'
        '<d v="2026-01-02T00:00:00"/><e v="#N/A"/><e v="#BOGUS"/><m/></sharedItems></cacheField>'
        "</cacheFields></pivotCacheDefinition>"
    )
    assert read_cache(root, "p", None).fields[0].items == (
        "a", 2.5, True, datetime.datetime(2026, 1, 2), ErrorCode("#N/A"), "#BOGUS", None,
    )  # fmt: skip


def test_a_pivot_whose_cache_is_missing_is_left_out():
    out = io.BytesIO()
    with zipfile.ZipFile(BASE) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            if info.filename != "xl/pivotTables/_rels/pivotTable1.xml.rels":
                dst.writestr(info, src.read(info))
    with xlio.open(io.BytesIO(out.getvalue())) as book:
        assert book["Pivot"].pivot_tables == ()


PIVOT_READ = Path(__file__).parent / "files" / "excel" / "pivot_read.xlsx"


def test_pivots_excel_built_in_several_shapes():
    """Capture ``pivot_read``: Excel names a second data field on one field with a ``2``."""
    with xlio.open(PIVOT_READ) as book:
        grid, nested, paged, counted = (book[s].pivot_tables[0] for s in ("P1", "P2", "P3", "P4"))
    assert (grid.location.ref, grid.row_fields, grid.column_fields) == ("A3:F8", (0,), (2,))
    assert [line.members for line in grid.column_items][:4] == [(0,), (1,), (2,), (3,)]
    assert [d.name for d in nested.data_fields] == ["Sum of Amount", "Count of Amount2"]
    assert [d.function for d in nested.data_fields] == ["sum", "count"]
    assert nested.column_fields == (-2,)
    assert [(line.repeat, line.members) for line in nested.row_items][:4] == [
        (0, (0,)), (1, (0,)), (1, (1,)), (1, (2,)),
    ]  # fmt: skip
    assert [line.data_field for line in nested.column_items] == [0, 1]
    assert paged.page_fields == (xlio.PageField(2, None),)
    assert counted.data_fields[0].name == "Count of Item"
    assert grid.cache.source == xlio.PivotSource("worksheet", "Data", "A1:D13")
