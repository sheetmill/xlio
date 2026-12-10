"""Reading slicers and timelines: the workbook's caches, the sheets' views, pivot filters and
calculated items."""

from __future__ import annotations

import datetime
import io
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import pytest

import xlio
from xlio._pivot import read_cache, read_pivot_table
from xlio._slicers import read_slicer_cache, read_slicers, read_timeline_cache, read_timelines

BASE = Path(__file__).parent / "files" / "excel" / "pivot_base.xlsx"
D = datetime.datetime
X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
SLICER_CACHE = (
    f'<slicerCacheDefinition xmlns="{X14}" name="Slicer_Region" sourceName="Region">'
    '<pivotTables><pivotTable tabId="2" name="PT"/><pivotTable tabId="9" name="Gone"/>'
    '</pivotTables><data><tabular pivotCacheId="77" sortOrder="descending" crossFilter="none" '
    'showMissing="0"><items count="3"><i x="1" s="1"/><i x="0"/><i x="2" s="1" nd="1"/></items>'
    "</tabular></data></slicerCacheDefinition>"
)
TIMELINE_CACHE = (
    f'<timelineCacheDefinition xmlns="{X15}" name="NativeTimeline_Date" sourceName="Date">'
    '<pivotTables><pivotTable tabId="2" name="PT"/></pivotTables><state pivotCacheId="77" '
    'filterType="dateBetween"><selection startDate="2024-03-01T00:00:00" '
    'endDate="2024-12-31T00:00:00"/><bounds startDate="2024-01-01T00:00:00" '
    'endDate="2026-01-01T00:00:00"/></state></timelineCacheDefinition>'
)


def test_a_slicer_cache_and_its_tables():
    cache = read_slicer_cache(ET.fromstring(SLICER_CACHE), "p.xml", {2: "Pivot"})
    assert (cache.name, cache.source_name, cache.pivot_cache_id) == ("Slicer_Region", "Region", 77)
    assert cache.tables == (("Pivot", "PT"),)  # tabId is the sheetId
    assert cache.items == (
        xlio.SlicerItem(1, True), xlio.SlicerItem(0), xlio.SlicerItem(2, True, True),
    )  # fmt: skip
    assert (cache.sort_order, cache.cross_filter, cache.show_missing) == (
        "descending", "none", False,
    )  # fmt: skip
    assert not cache.olap
    # a connection to a sheet the workbook lacks is listed, not dropped
    assert [u.path for u in cache.unparsed] == ["slicerCacheDefinition/pivotTables/pivotTable"]


def test_slicers_of_a_data_model_and_of_a_table():
    olap = (
        f'<slicerCacheDefinition xmlns="{X14}" name="S" sourceName="[T].[F]"><data>'
        '<olap pivotCacheId="3"><levels count="0"/></olap></data></slicerCacheDefinition>'
    )
    cache = read_slicer_cache(ET.fromstring(olap), "", {})
    assert cache.olap
    assert (cache.pivot_cache_id, cache.items) == (3, ())
    assert [u.path for u in cache.unparsed] == ["slicerCacheDefinition/data/olap"]
    table = (f'<slicerCacheDefinition xmlns="{X14}" name="S" sourceName="F"><extLst><ext uri="u"/>'
             "</extLst></slicerCacheDefinition>")  # fmt: skip
    cache = read_slicer_cache(ET.fromstring(table), "", {})
    assert (cache.pivot_cache_id, cache.tables, cache.olap) == (None, (), False)
    assert [u.path for u in cache.unparsed] == ["slicerCacheDefinition/extLst"]


def test_a_timeline_cache():
    cache = read_timeline_cache(ET.fromstring(TIMELINE_CACHE), "p.xml", {2: "Pivot"})
    assert cache == xlio.TimelineCache(
        "NativeTimeline_Date", "Date", 77, (("Pivot", "PT"),), "dateBetween",
        (D(2024, 3, 1), D(2024, 12, 31)), (D(2024, 1, 1), D(2026, 1, 1)), "p.xml",
    )  # fmt: skip


def test_the_views():
    slicers = read_slicers(ET.fromstring(
        f'<slicers xmlns="{X14}"><slicer name="R" cache="C" caption="Area" rowHeight="241300" '
        'columnCount="2" style="SlicerStyleDark1"/><slicer name="Q" cache="C"/></slicers>'
    ))  # fmt: skip
    assert slicers == [  # 241300 EMUs: 19 points
        xlio.Slicer("R", "C", "Area", 19.0, 2, 0, "SlicerStyleDark1"), xlio.Slicer("Q", "C"),
    ]  # fmt: skip
    timelines = read_timelines(ET.fromstring(
        f'<timelines xmlns="{X15}"><timeline name="Date" cache="C" caption="Date" level="2" '
        'selectionLevel="3" scrollPosition="2024-03-01T00:00:00"/>'
        '<timeline name="Day" cache="C" style="TimeSlicerStyleDark1"/></timelines>'
    ))  # fmt: skip
    assert timelines == [
        xlio.Timeline("Date", "C", "Date", 2, 3, D(2024, 3, 1)),
        xlio.Timeline("Day", "C", style="TimeSlicerStyleDark1"),
    ]


def test_through_the_relationships():
    """The caches from the workbook part, the views from their sheet."""
    rel = "http://schemas.microsoft.com/office/2007/relationships/"
    out = io.BytesIO()
    with zipfile.ZipFile(BASE) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            data = src.read(info)
            for part, kind, target in (
                ("workbook.xml.rels", "slicerCache", "slicerCaches/slicerCache1.xml"),
                ("sheet2.xml.rels", "slicer", "../slicers/slicer1.xml"),
            ):
                if info.filename.endswith(part):
                    link = f'<Relationship Id="rIdS" Type="{rel}{kind}" Target="{target}"/>'
                    data = data.replace(b"</Relationships>", f"{link}</Relationships>".encode())
            dst.writestr(info, data)
        dst.writestr("xl/slicerCaches/slicerCache1.xml", SLICER_CACHE)
        view = f'<slicers xmlns="{X14}"><slicer name="R" cache="Slicer_Region"/></slicers>'
        dst.writestr("xl/slicers/slicer1.xml", view)
    with xlio.open(io.BytesIO(out.getvalue())) as book:
        (cache,) = book.slicer_caches
        assert cache.part == "xl/slicerCaches/slicerCache1.xml"
        assert [s.slicers for s in book if s.slicers] == [(xlio.Slicer("R", "Slicer_Region"),)]
        assert book.timeline_caches == ()
        assert all(s.timelines == () for s in book)


CACHE = (
    f'<pivotCacheDefinition xmlns="{MAIN}"><cacheFields count="2"><cacheField name="Region">'
    '<sharedItems count="3"><s v="East"/><s v="West"/><s v="EW" f="1"/></sharedItems></cacheField>'
    '<cacheField name="Date"><sharedItems/></cacheField></cacheFields><calculatedItems count="2">'
    '<calculatedItem formula="Region[East]+Region[West]"><pivotArea cacheIndex="1"><references '
    'count="1"><reference field="0" count="1"><x v="2"/></reference></references></pivotArea>'
    '</calculatedItem><calculatedItem formula="1"><pivotArea/></calculatedItem></calculatedItems>'
    '<extLst><ext uri="{725AE2AE-9491-48be-B2B4-4EB974FC3084}"><x14:pivotCacheDefinition '
    f'xmlns:x14="{X14}" pivotCacheId="77"/></ext></extLst></pivotCacheDefinition>'
)
TABLE = (
    f'<pivotTableDefinition xmlns="{MAIN}" name="PT"><pivotFields count="2"><pivotField><items>'
    '<item x="0"/><item x="1"/><item f="1" x="2"/></items></pivotField><pivotField/></pivotFields>'
    '<filters count="2"><filter fld="1" type="dateBetween" evalOrder="-1" id="3" name="Date">'
    '<autoFilter ref="A1"><filterColumn colId="0"><customFilters and="1"><customFilter '
    'operator="greaterThanOrEqual" val="45352"/><customFilter operator="lessThanOrEqual" '
    'val="45657"/></customFilters></filterColumn></autoFilter><extLst><ext '
    'uri="{0605FD5F-26C8-4aeb-8148-2DB25E43C511}"><x15:pivotFilter '
    f'xmlns:x15="{X15}" useWholeDay="1"/></ext></extLst></filter>'
    '<filter fld="0" type="valueBetween" id="1" iMeasureFld="1" stringValue1="2" '
    'stringValue2="5"><extLst><ext uri="other"/></extLst></filter>'
    "</filters></pivotTableDefinition>"
)


def test_filters_and_calculated_items():
    cache = read_cache(ET.fromstring(CACHE), "", 1)
    assert cache.pivot_cache_id == 77
    assert [u.path for u in cache.unparsed] == [
        "calculatedItems/calculatedItem", "pivotCacheDefinition/extLst",
    ]  # fmt: skip
    table = read_pivot_table(ET.fromstring(TABLE), "", cache)
    assert table.calculated_items == (
        xlio.CalculatedItem(0, "EW", "Region[East]+Region[West]"),
    )  # fmt: skip
    assert [(i.value, i.calculated) for i in table.fields[0].items] == [
        ("East", False), ("West", False), ("EW", True),
    ]  # fmt: skip
    dates, label = table.filters
    assert (dates.field, dates.filter_type, dates.id, dates.eval_order, dates.name) == (
        1, "dateBetween", 3, -1, "Date",
    )  # fmt: skip
    assert dates.whole_day
    assert (dates.data_field, dates.value1, dates.value2) == (None, None, None)
    assert dates.auto_filter is not None
    assert [c.value for c in dates.auto_filter.columns[0].custom] == ["45352", "45657"]
    assert label == xlio.PivotFilter(
        0,
        "valueBetween",
        1,
        0,
        whole_day=False,
        data_field=1,
        value1="2",
        value2="5",
    )
    assert [u.path for u in table.unparsed] == ["filter/extLst"]


@pytest.mark.parametrize("text", ["x", "", "-1", "1e3"])
def test_numbers_that_are_none_take_their_defaults(text):
    slicers = read_slicers(ET.fromstring(
        f'<slicers xmlns="{X14}"><slicer name="R" cache="C" columnCount="{text}"/></slicers>'
    ))  # fmt: skip
    assert slicers[0].column_count == 1
