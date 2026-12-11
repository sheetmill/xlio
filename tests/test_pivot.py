"""Reading pivot tables: ``Sheet.pivot_tables``, on Excel's own pivot (``pivot_base``)."""

from __future__ import annotations

import datetime
import io
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import pytest
from capture import pivot_load

import xlio
from xlio import ErrorCode
from xlio._pivot import read_cache, read_pivot_table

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


def test_settings_of_the_cache_the_table_and_a_field():
    """Auto Refresh, the items kept, the Values row and new items in a manual filter."""
    main = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    auto = ('<extLst><ext uri="{DA1E1B2C-A1EE-400B-A0BD-712935E3C959}" xmlns:xlpar="urn:a">'
            "<xlpar:autoRefresh>%s</xlpar:autoRefresh></ext></extLst>")  # fmt: skip
    cache = '<pivotCacheDefinition %s%s><cacheFields><cacheField name="A"/></cacheFields>%s%s'

    def read(attrs: str, ext: str):
        root = ET.fromstring(cache % (main, attrs, ext, "</pivotCacheDefinition>"))
        return read_cache(root, "", 1)

    plain, kept = read("", ""), read(' missingItemsLimit="0"', auto % 1)
    assert (plain.auto_refresh, plain.missing_items_limit) == (False, None)
    assert (kept.auto_refresh, kept.missing_items_limit) == (True, 0)
    assert not read("", auto % 0).auto_refresh
    hides = ('<extLst><ext uri="{962EF5D1-5CA2-4c93-8EF4-DBF5C05439D2}" xmlns:x14="urn:b">'
             '<x14:pivotTableDefinition hideValuesRow="1"/></ext></extLst>')  # fmt: skip
    table = (f"<pivotTableDefinition {main}><pivotFields><pivotField %s/></pivotFields>%s"
             "</pivotTableDefinition>")  # fmt: skip
    shown = read_pivot_table(ET.fromstring(table % ("", "")), "", plain)
    hidden = read_pivot_table(
        ET.fromstring(table % ('includeNewItemsInFilter="1"', hides)), "", plain)  # fmt: skip
    assert shown.show_values_row
    assert not hidden.show_values_row
    assert [t.fields[0].include_new_items for t in (shown, hidden)] == [False, True]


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


def test_records_stream_as_the_source_holds_them():
    """The cache's records, shared items resolved, against the source range Excel read."""
    book = xlio.open(Path(__file__).parent / "files" / "excel" / "pivot_read.xlsx")
    (table, *_) = book["P1"].pivot_tables
    source = [
        tuple(c.value for c in row)
        for row in _rows(book["Data"], table.cache.source.ref)  # type: ignore[union-attr]
    ][1:]
    assert list(table.cache.records()) == source
    assert table.cache.record_count == len(source)


def _rows(sheet: xlio.Sheet, ref: str) -> list[list[xlio.Cell]]:
    rows: dict[int, list[xlio.Cell]] = {}
    for cell in sheet.cells(ref):
        rows.setdefault(cell.row, []).append(cell)
    return [rows[r] for r in sorted(rows)]


def test_shared_items_flags_and_bounds():
    root = ET.fromstring(
        '<pivotCacheDefinition xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        '<cacheFields count="3"><cacheField name="T"><sharedItems containsBlank="1" count="2">'
        '<s v="a"/><m/></sharedItems></cacheField>'
        '<cacheField name="N" numFmtId="0"><sharedItems containsSemiMixedTypes="0" '
        'containsString="0" containsNumber="1" containsInteger="1" minValue="1" maxValue="11"/>'
        '</cacheField><cacheField name="D" numFmtId="14"><sharedItems containsSemiMixedTypes="0" '
        'containsNonDate="0" containsDate="1" containsString="0" minDate="2024-01-05T00:00:00" '
        'maxDate="2024-03-01T00:00:00" count="1"><d v="2024-01-05T00:00:00"/></sharedItems>'
        "</cacheField></cacheFields></pivotCacheDefinition>"
    )
    text, number, date = read_cache(root, "p", None).fields
    assert (text.contains_blank, text.contains_string, text.contains_number) == (True, True, False)
    assert (number.contains_semi_mixed_types, number.contains_string, number.contains_integer,
            number.min_value, number.max_value) == (False, False, True, 1.0, 11.0)  # fmt: skip
    assert (date.contains_non_date, date.contains_date, date.min_date, date.max_date) == (
        False, True, datetime.datetime(2024, 1, 5), datetime.datetime(2024, 3, 1))  # fmt: skip


def test_a_missing_item_and_a_sorted_field():
    from xlio._pivot import _field

    element = ET.fromstring(
        '<pivotField xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'axis="axisRow" sortType="ascending"><items count="3"><item x="0"/><item m="1" x="1"/>'
        '<item t="default"/></items></pivotField>'
    )
    field = _field(element, xlio.CacheField("R", ("East", "North")), [])
    assert field.sort_type == "ascending"
    assert [(i.value, i.missing) for i in field.items] == [("East", False), ("North", True),
                                                           (None, False)]  # fmt: skip


def test_the_children_of_fields_not_modeled_are_listed():
    from xlio._pivot import read_pivot_table

    cache = read_cache(
        ET.fromstring(
            f'<pivotCacheDefinition xmlns="{MAIN}"><cacheFields count="2">'
            '<cacheField name="R"><sharedItems/><mpMap v="1"/><extLst/></cacheField>'
            '<cacheField name="V"><sharedItems/></cacheField></cacheFields></pivotCacheDefinition>'
        ),
        "c",
        None,
    )
    assert [u.path for u in cache.unparsed] == ["cacheField/mpMap", "cacheField/extLst"]
    table = read_pivot_table(
        ET.fromstring(
            f'<pivotTableDefinition xmlns="{MAIN}" name="P"><pivotFields count="2">'
            '<pivotField axis="axisRow"><items count="1"><item t="default"/></items>'
            "<autoSortScope><pivotArea/></autoSortScope><extLst/></pivotField>"
            '<pivotField dataField="1"/></pivotFields>'
            '<pageFields count="1"><pageField fld="0"><extLst/></pageField></pageFields>'
            '<dataFields count="1"><dataField fld="1"><extLst/></dataField></dataFields>'
            "</pivotTableDefinition>"
        ),
        "t",
        cache,
    )
    assert [u.path for u in table.unparsed] == [
        "pivotField/autoSortScope", "pivotField/extLst", "pageField/extLst", "dataField/extLst",
    ]  # fmt: skip
    assert [i.type for i in table.fields[0].items] == ["default"]


def test_records_are_bounded():
    from xlio._package import LimitError
    from xlio._pivot import read_records

    data = (
        b'<pivotCacheRecords xmlns="x">'
        + b'<r><n v="1"/><n v="2"/></r>' * 10
        + b"</pivotCacheRecords>"
    )
    fields = (xlio.CacheField("a", ()), xlio.CacheField("b", ()))
    assert len(list(read_records(io.BytesIO(data), "p", fields, 20))) == 10
    with pytest.raises(LimitError):
        list(read_records(io.BytesIO(data), "p", fields, 19))


GROUPED = Path(__file__).parent / "files" / "pivot_group"


def _cache(case: str) -> xlio.PivotCache:
    with xlio.open(GROUPED / f"{case}.grouped.xlsx") as book:
        (table,) = book["Pivot"].pivot_tables
        return table.cache


def test_dates_grouped_by_periods_add_fields():
    """Capture ``pivot_group``, case ``dates_ymq`` (dates grouped by three periods)."""
    cache = _cache("dates_ymq")
    names = [f.name for f in cache.fields]
    assert names == ["Date", "Num", "Amount", "Months (Date)", "Quarters (Date)", "Years (Date)"]
    date = cache.fields[0]
    assert date.group == xlio.FieldGroup(parent=5)
    assert date.database_field
    start, end = datetime.datetime(2023, 11, 20), datetime.datetime(2025, 2, 15)
    for field, period in zip(cache.fields[3:], ("months", "quarters", "years"), strict=True):
        assert not field.database_field
        assert field.items == ()
        assert field.group is not None
        assert field.group.base == 0
        assert field.group.range == xlio.GroupRange(period, start, end)
    years = cache.fields[5].group
    assert years is not None
    assert years.items == ("<11/20/23", "2023", "2024", "2025", ">2/15/25")
    assert [u.path for u in cache.unparsed] == ["pivotCacheDefinition/extLst"]
    with xlio.open(GROUPED / "dates_ymq.grouped.xlsx") as book:  # records: the source's fields
        assert len(next(iter(book["Pivot"].pivot_tables[0].cache.records()))) == 3


def test_numbers_grouped_in_place_and_by_hand():
    numbers = _cache("numbers_10").fields[1]
    assert numbers.group == xlio.FieldGroup(
        base=1, range=xlio.GroupRange("range", 2.5, 58.75, 10),
        items=numbers.group.items if numbers.group else (),
    )  # fmt: skip
    assert numbers.group is not None
    assert numbers.group.items[:2] == ("<2.5", "2.5-12.5")
    fixed = _cache("numbers_fixed").fields[1].group
    assert fixed is not None
    assert fixed.range == xlio.GroupRange("range", 0, 60, 25, auto_start=False, auto_end=False)
    cache = _cache("discrete")
    assert cache.fields[1].group == xlio.FieldGroup(parent=3)
    by_hand = cache.fields[3]
    assert (by_hand.name, by_hand.database_field) == ("Num2", False)
    assert by_hand.group is not None
    assert by_hand.group.base == 1
    assert by_hand.group.range is None
    assert len(by_hand.group.discrete) == len(cache.fields[1].items)
    assert by_hand.group.items[-1] == "Group1"


def test_a_range_on_the_source_field_itself():
    """The corpus's other form: ``rangePr`` on a database field, ``Years`` added unsuffixed."""
    root = ET.fromstring(
        f'<pivotCacheDefinition xmlns="{MAIN}"><cacheFields count="2">'
        '<cacheField name="When" numFmtId="14"><sharedItems containsSemiMixedTypes="0" '
        'containsNonDate="0" containsDate="1" containsString="0"/><fieldGroup par="1" base="0">'
        '<rangePr groupBy="months" startDate="2024-01-01T00:00:00" endDate="2024-12-31T00:00:00"/>'
        '<groupItems count="2"><s v="&lt;1/1/2024"/><s v="Jan"/></groupItems></fieldGroup>'
        '</cacheField><cacheField name="Years" numFmtId="0" databaseField="0"><fieldGroup base="0">'
        '<rangePr groupBy="years" startDate="2024-01-01T00:00:00" endDate="2024-12-31T00:00:00"/>'
        '<groupItems count="1"><s v="2024"/></groupItems></fieldGroup></cacheField></cacheFields>'
        "</pivotCacheDefinition>"
    )
    cache = read_cache(root, "p", None)
    when, years = cache.fields
    assert when.database_field
    assert not years.database_field
    assert when.group is not None
    assert years.group is not None
    assert (when.group.parent, when.group.base) == (1, 0)
    assert when.group.range is not None
    assert when.group.range.group_by == "months"
    assert when.group.items == ("<1/1/2024", "Jan")
    assert years.group.range is not None
    assert years.group.range.interval == 1
    assert cache.unparsed == ()


def test_dates_excel_groups_on_its_own():
    """A date field ticked in the field list (capture ``pivot_autogroup``, Windows): the form
    of a grouping by months, quarters and years, the date field kept on the rows, innermost."""
    with xlio.open(GROUPED / "auto.grouped.xlsx") as book:
        (table,) = book["Pivot"].pivot_tables
    names = [f.name for f in table.cache.fields]
    assert names[3:] == ["Months (Date)", "Quarters (Date)", "Years (Date)"]
    assert table.cache.fields[0].group == xlio.FieldGroup(parent=5)
    assert table.row_fields == (5, 4, 3, 0)


def _changed(old: bytes, new: bytes) -> bytes:
    """``pivot_base.xlsx`` with its table part's ``old`` replaced by ``new``."""
    out = io.BytesIO()
    with zipfile.ZipFile(BASE) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if info.filename == "xl/pivotTables/pivotTable1.xml":
                assert old in part
                part = part.replace(old, new, 1)
            dst.writestr(info, part)
    return out.getvalue()


@pytest.mark.parametrize(
    ("attributes", "subtotals"),
    [
        (b' sumSubtotal="1"', ("sum",)),  # as Excel writes a field's functions
        (b' maxSubtotal="1" minSubtotal="1"', ("max", "min")),
        (b' defaultSubtotal="1" sumSubtotal="1"', ("default", "sum")),
        (b' defaultSubtotal="0"', ()),
        (b"", ("default",)),
    ],
)
def test_a_fields_subtotal_functions_replace_the_automatic_one(attributes, subtotals):
    data = _changed(b'<pivotField axis="axisRow" showAll="0"',
                    b'<pivotField axis="axisRow" showAll="0"' + attributes)  # fmt: skip
    region = _table(data).fields[0]
    assert region.subtotals == subtotals


@pytest.mark.parametrize(
    "shown",
    ["percentOfParentRow", "percentOfParentCol", "percentOfParent", "percentOfRunningTotal",
     "rankAscending", "rankDescending"],
)  # fmt: skip
def test_the_values_shown_as_in_the_x14_extension(shown):
    ext = (
        b'<extLst><ext uri="{E15A36E0-9728-4e99-A89B-3F7291B0FE68}" '
        b'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
        b'<x14:dataField pivotShowAs="' + shown.encode() + b'"/></ext></extLst>'
    )
    data = _changed(b'<dataField name="Sum of Amount" fld="2" baseField="0" baseItem="0"/>',
                    b'<dataField name="Sum of Amount" fld="2" baseField="0" baseItem="0">'
                    + ext + b"</dataField>")  # fmt: skip
    (field,) = _table(data).data_fields
    assert field.show_data_as == shown


def _captured_tables(suite: str) -> list[tuple[str, str, xlio.PivotTable]]:
    """Each case's pivot table as Excel saved it in capture ``suite``, both platforms."""
    from xlio._pivot import read_pivot_table

    out = []
    root = Path(__file__).parent / "captures"
    for path in (root / f"{suite}.tsv", root / "windows" / f"{suite}.tsv"):
        parts: dict[str, dict[str, str]] = {}
        for line in path.read_text(encoding="utf-8").splitlines():
            row = line.split("\t")
            if len(row) > 3 and row[1] == "part":  # one line: the declaration's break escaped
                parts.setdefault(row[0], {})[row[2]] = row[3].split("?>", 1)[-1].lstrip("\\rn")
        for case, found in parts.items():
            cache = read_cache(ET.fromstring(found["xl/pivotCache/pivotCacheDefinition.xml"]),
                               "c", None)  # fmt: skip
            text = found["xl/pivotTables/pivotTable.xml"]
            out.append((case, text, read_pivot_table(ET.fromstring(text), "t", cache)))
    return out


def test_repeated_labels_blank_lines_and_sorts_by_values_as_excel_writes_them():
    """``fillDownLabels``, ``insertBlankRow`` and ``autoSortScope`` read from Excel's own parts
    (captures ``pivot_layout_options``, ``pivot_options``), none of them left unparsed."""
    import re

    seen = set()
    for suite in ("pivot_layout_options", "pivot_options"):
        for case, text, table in _captured_tables(suite):
            elements = re.findall(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", text)
            assert len(elements) == len(table.fields)
            for element, f in zip(elements, table.fields, strict=True):
                assert f.repeat_labels == ('fillDownLabels="1"' in element)
                assert f.blank_line == ('insertBlankRow="1"' in element)
                scope = re.search(r"<autoSortScope>.*?</autoSortScope>", element)
                if scope is None:
                    assert f.sort_by is None
                    continue
                refs = [(int(a), int(b)) for a, b in re.findall(
                    r'<reference field="(\d+)"[^>]*><x v="(\d+)"/>', scope[0])]  # fmt: skip
                assert f.sort_by == xlio.PivotSortScope(
                    next(x for a, x in refs if a == 4294967294),
                    tuple((a, x) for a, x in refs if a != 4294967294),
                ), case
                seen.add(f.sort_by.line != ())
            paths = {u.path for u in table.unparsed}
            assert not paths & {"pivotField/autoSortScope", "pivotField/extLst"}, case
            seen |= {f.repeat_labels for f in table.fields} | {"blank" for f in table.fields
                                                               if f.blank_line}  # fmt: skip
    assert seen >= {True, False, "blank"}  # a line given, the grand total's, each setting


def test_sort_scopes_and_extensions_not_in_excel_s_form_stay_unparsed():
    from xlio._pivot import read_pivot_table

    x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
    fill = ('<ext uri="{2946ED86-A175-432a-8AC1-64E0C546D7DE}" xmlns:x14="' + x14 + '">'
            '<x14:pivotField fillDownLabels="1"/></ext>')  # fmt: skip
    area = ('<pivotArea dataOnly="0" outline="0" fieldPosition="0"><references count="1">'
            '<reference field="4294967294" count="1" selected="0"><x v="1"/></reference>'
            "</references></pivotArea>")  # fmt: skip
    outlined = area.replace(' outline="0"', ' outline="1"')
    ignored = fill.replace("fillDownLabels", "ignore")
    cache = read_cache(ET.fromstring(
        f'<pivotCacheDefinition xmlns="{MAIN}"><cacheFields count="4"><cacheField name="A"/>'
        '<cacheField name="B"/><cacheField name="C"/><cacheField name="D"/></cacheFields>'
        "</pivotCacheDefinition>"), "c", None)  # fmt: skip
    table = read_pivot_table(ET.fromstring(
        f'<pivotTableDefinition xmlns="{MAIN}" name="P"><pivotFields count="4">'
        f'<pivotField insertBlankRow="1"><autoSortScope>{area}</autoSortScope>'
        f"<extLst>{fill}</extLst></pivotField>"
        f"<pivotField><autoSortScope>{outlined}</autoSortScope>"
        f"<extLst>{ignored}</extLst></pivotField>"
        f'<pivotField><extLst>{fill}<ext uri="{{X}}"/></extLst></pivotField>'
        "<pivotField><autoSortScope><pivotArea/></autoSortScope></pivotField>"
        "</pivotFields></pivotTableDefinition>"), "t", cache)  # fmt: skip
    a, b, c, d = table.fields
    assert (a.blank_line, a.repeat_labels, a.sort_by) == (True, True, xlio.PivotSortScope(1))
    assert (b.blank_line, b.repeat_labels, b.sort_by) == (False, False, None)
    assert (c.repeat_labels, c.sort_by, d.sort_by) == (True, None, None)
    assert [u.path for u in table.unparsed] == [
        "pivotField/autoSortScope", "pivotField/extLst", "pivotField/extLst",
        "pivotField/autoSortScope",
    ]  # fmt: skip


def test_a_field_given_with_only_its_name():
    f = xlio.PivotField("Region", subtotals=())
    assert (f.caption, f.axis, f.data_field, f.items) == (None, None, False, ())
    assert (f.compact, f.outline, f.show_all, f.sort_by) == (None, None, None, None)
