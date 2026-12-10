"""Slicers and timelines added, removed, connected and chosen in, as Excel does it (captures
``pivot_slicers``, ``pivot_slicer_edits``)."""

from __future__ import annotations

import dataclasses
import datetime
import io
import re
import xml.etree.ElementTree as ET
from pathlib import Path
from typing import Any

import pytest
from capture import pivot_slicer_edits, pivot_slicers

import xlio
import xlio.edit
from tests.test_pivot_refresh import _refresh_of, _rows
from tests.test_pivot_slicers import _value
from xlio import _slicer_parts
from xlio._pivot import read_cache, read_pivot_table, read_records
from xlio._slicers import read_slicer_cache, read_timeline_cache
from xlio.edit import PivotRefresh

Key = tuple[str, str]


def _before(case: str) -> bytes:
    return (pivot_slicers.FILES / f"{case}.before.xlsx").read_bytes()


def _state(data: bytes) -> dict[Key, PivotRefresh]:
    """Every pivot table's refresh, as the file holds it."""
    out = {}
    with xlio.open(io.BytesIO(data)) as book:
        drivers = (*book.slicer_caches, *book.timeline_caches)
        for sheet in book:
            cells = {(c.row, c.column): c.value for c in sheet.cells()}
            for t in sheet.pivot_tables:
                driven = {c.source_name for c in drivers if (sheet.name, t.name) in c.tables}
                refresh = _refresh_of(t, list(t.cache.records()), cells, driven)
                out[sheet.name, t.name] = refresh
    return out


def _parts(data: bytes) -> dict[str, str]:
    """The pivot, slicer and timeline parts and the sheets' cells, without what names a file's own
    revision and cache."""
    out = {}
    for kind, name, text, *rest in pivot_slicers.records(data):
        plain = re.sub(
            r'\s?xr10:uid="\{[^}]*\}"|\sxr:uid="\{[^}]*\}"', "", "\t".join([text, *rest])
        )
        plain = re.sub(r'(pivotCacheId|cacheId)="\d+"', r'\1="*"', plain)
        out[f"{kind} {name}"] = re.sub(r'(<filter [^>]*? id=)"\d+"', r'\1"*"', plain)
    return out


def _edited(data: bytes, change) -> bytes:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        change(package.book)
        package.save_to(out)
    return out.getvalue()


CHOICES = [
    ("timeline_selected", "timeline_selected", "Slicer_Product", ["pear", "cherry"]),
    ("two_slicers", "two_slicers", "Slicer_Product", ["cherry", "pear"]),
    ("all", "two_of_four", "Slicer_Region", ["East", "west"]),
    ("all", "gone_selected", "Slicer_Region", ["North", "East"]),
    ("gone_selected", "one", "Slicer_Region", ["South"]),
    ("one", "cleared", "Slicer_Region", None),
    ("page_all", "page", "Slicer_Product", ["pear", "Apple"]),
    ("page", "page_one", "Slicer_Product", ["pear"]),
    ("page_chosen_first", "page_one", "Slicer_Product", ["pear"]),
]


@pytest.mark.parametrize(("before", "after", "cache", "items"), CHOICES)
def test_items_chosen_as_excel_chooses_them(before, after, cache, items):
    expected = _before(after)
    key = ("Pivot", "PT")
    refreshes = {key: _state(expected)[key]}
    made = _edited(_before(before), lambda b: b.set_slicer_items(cache, items, refreshes))
    assert _parts(made) == _parts(expected)


def test_dates_chosen_as_excel_chooses_them():
    expected = _before("timeline")
    refreshes = _state(expected)
    days = (datetime.datetime(2024, 3, 1), datetime.datetime(2024, 12, 31, 9))
    none = _before("timeline_none")
    made = _edited(none, lambda b: b.set_timeline_selection("nativetimeline_date", days, refreshes))
    assert _parts(made) == _parts(expected)
    cleared = _edited(
        made, lambda b: b.set_timeline_selection("NativeTimeline_Date", None, _state(none))
    )
    assert _parts(cleared) == _parts(none)


# Slicers and timelines added, removed, connected and disconnected ------------------------------

ROWS = Path(__file__).parent / "captures" / "windows" / "pivot_slicer_edits.tsv"


def _sheets(data: bytes) -> dict[int, str]:
    with xlio.open(io.BytesIO(data)) as book:
        return book._sheet_names()


def _excel(
    case: str, suite: Any = pivot_slicer_edits
) -> tuple[bytes, list[list[str]], dict[Key, PivotRefresh]]:
    """The workbook before the edit, what Excel's edit made of it, and its tables' refreshes."""
    data = suite.before(case)
    rows = _rows(ROWS.with_name(f"{suite.SUITE}.tsv"), case)
    sheets = _sheets(data)
    parts = {r[1]: r[2].replace("\\r\\n", "\r\n") for r in rows if r[0] == "part"}
    drivers: list[xlio.SlicerCache | xlio.TimelineCache] = []
    for name, text in parts.items():
        if "/slicerCaches/" in name:
            drivers.append(read_slicer_cache(ET.fromstring(text.encode()), name, sheets))
        if "/timelineCaches/" in name:
            drivers.append(read_timeline_cache(ET.fromstring(text.encode()), name, sheets))
    cells: dict[str, dict] = {}
    for r in rows:
        if r[0] == "cell":
            sheet, at = r[1].rsplit("!", 1)
            column, row = map(int, at.split(","))
            cells.setdefault(sheet, {})[row, column] = _value(r[2])
    definition = next(n for n in parts if "pivotCacheDefinition" in n)
    cache = read_cache(ET.fromstring(parts[definition].encode()), definition, None)
    stream = io.BytesIO(parts[definition.replace("Definition", "Records")].encode())
    records = list(read_records(stream, "r", cache.fields, 1 << 20))
    out = {}
    with xlio.open(io.BytesIO(data)) as book:
        tables = [(s.name, t.name, t.part) for s in book for t in s.pivot_tables]
    for sheet, name, part in tables:
        table = read_pivot_table(ET.fromstring(parts[part].encode()), part, cache)
        driven = {c.source_name for c in drivers if (sheet, name) in c.tables}
        out[sheet, name] = _refresh_of(table, records, cells[sheet], driven)
    return data, rows, out


def _normal_row(kind: str, name: str, text: str) -> str:
    text = text.replace("&#13;", "\\r").replace("\r", "\\r").replace("\n", "\\n")
    text = re.sub(
        r'\s(?:xr10:uid|xr:uid|scrollPosition|mc:Ignorable|xmlns:[\w]+)="[^"]*"', "", text
    )
    text = re.sub(r'(pivotCacheId|cacheId)="\d+"', r'\1="*"', text)
    text = re.sub(r'(<filter [^>]*? id=)"\d+"', r'\1"*"', text)
    text = re.sub(r' r:id="\w+"|<a16:creationId[^>]*/>|(?<=<mc:Fallback) xmlns=""', "", text)
    if kind == "extensions":  # an empty entry Excel adds beside a list, and leaves out without one
        text = re.sub(r"<ext [^>]*><x14:workbookPr/></ext>", "", text)
        text = text.replace("<extLst></extLst>", "")
    return f"{kind} {re.sub(r'[0-9]+(?=[.]xml)', '', name)}\t{text}"


def _compared(rows: list[list[str]]) -> list[str]:
    kept = ("part", "names", "extensions", "cell")
    out = []
    for kind, name, *rest in rows:
        if kind not in kept:
            continue
        text = "\t".join(rest)
        if kind == "cell":  # a header's filter button, which its format shows
            text = re.sub(r'\spivotButton="1"', "", text)
        line = _normal_row(kind, name, text)
        if not line.endswith("\t"):
            out.append(line)
    return sorted(out)


def _box(rows: list[list[str]], name: str) -> xlio.edit.DrawingBox:
    """Where Excel put a view's shape."""
    for r in rows:
        if r[0] != "part" or "/drawings/" not in r[1]:
            continue
        for anchor in re.findall(r"<xdr:twoCellAnchor.*?</xdr:twoCellAnchor>", r[2]):
            if f'name="{name}"/>' not in anchor:
                continue
            at = [int(n) for n in re.findall(r"<xdr:(?:col|colOff|row|rowOff)>(\d+)<", anchor)]
            corners = [xlio.Marker(*at[k : k + 4]) for k in (0, 4)]
            place = [int(n) for n in re.findall(r'(?:x|y|cx|cy)="(\d+)"', anchor)][-4:]
            return xlio.edit.DrawingBox(
                xlio.Anchor("twoCell", corners[0], corners[1], edit_as="oneCell"), *place
            )
    raise KeyError(name)


def _package(data: bytes, change) -> bytes:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        change(package)
        package.save_to(out)
    return out.getvalue()


ADDED = {
    "add_rows": "Region", "add_off": "Product", "add_number": "Code", "add_date": "Date",
    "add_beside_choice": "Product", "add_hidden": "Region", "add_page_chosen": "Product",
    "add_elsewhere": "Region", "add_shared": "Product", "add_timeline": "Date",
    "add_timeline_chosen": "Date", "add_timeline_rows": "Date", "add_timeline_beside": "Date",
}  # fmt: skip


@pytest.mark.parametrize(("case", "field"), ADDED.items())
def test_added_as_excel_adds_it(case, field):
    data, rows, refreshes = _excel(case)
    sheet = "Data" if case == "add_elsewhere" else "Pivot"
    key = ("Pivot", "PT")
    given = {key: refreshes[key]}
    box = _box(rows, field)
    if "timeline" not in case:
        made = _package(data, lambda p: p.sheet(sheet).add_slicer(field, [key], given, box=box))
    else:
        every = given
        if case in ("add_timeline_chosen", "add_timeline_rows"):  # its dates chosen in two steps
            every = {key: _every_date(data, key, refreshes[key])}
        made = _package(data, lambda p: p.sheet(sheet).add_timeline(field, [key], every, box=box))
        if every is not given:
            days = (datetime.datetime(2024, 3, 1), datetime.datetime(2024, 12, 31))
            made = _edited(
                made, lambda b: b.set_timeline_selection("NativeTimeline_Date", days, given)
            )
    ours, excels = _compared(pivot_slicer_edits.records(made)), _compared(rows)
    if case == "add_hidden":  # Excel numbers past the shape it deleted before
        excels = [r.replace('<xdr:cNvPr id="3"', '<xdr:cNvPr id="2"') for r in excels]
    assert ours == excels


def _every_date(data: bytes, key: Key, after: PivotRefresh) -> PivotRefresh:
    """The table before the edit, the field's items and shared items as after it."""
    bare = _state(data)[key]
    return dataclasses.replace(
        bare, items={**after.items, **bare.items}, shared_items={**after.shared_items,
                                                                 **bare.shared_items},
    )  # fmt: skip


PT, COPY = ("Pivot", "PT"), ("Pivot (2)", "PT")
TAKEN = {
    "remove": ("Region", ()), "remove_off": ("Product", (PT,)), "remove_page": ("product", ()),
    "remove_page_one": ("Product", ()), "remove_one_of_two": ("Region", ()),
    "remove_timeline": ("Date", (PT,)), "remove_timeline_rows": ("Date", ()),
}  # fmt: skip
"""A removal: the view, and the tables that change (the field on no axis)."""
TABLES = {
    "connect": ("Slicer_Region", (PT, COPY), (COPY,)),
    "move": ("slicer_region", (COPY,), (COPY,)),
    "disconnect": ("Slicer_Region", (), ()),
    "disconnect_off": ("Slicer_Product", (), (PT,)),
    "disconnect_page": ("Slicer_Product", (), ()),
    "disconnect_timeline": ("NativeTimeline_Date", (), (PT,)),
    "disconnect_timeline_rows": ("NativeTimeline_Date", (), ()),
    "connect_timeline": ("Slicer_Region", (PT, COPY), (COPY,)),  # the slicer beside one
}
"""A connection changed: the cache, the tables it has then, and the tables that change."""


@pytest.mark.parametrize("case", [*TAKEN, *TABLES])
def test_taken_away_as_excel_does(case):
    data, rows, refreshes = _excel(case)
    if case in TAKEN:
        name, changed = TAKEN[case]
        what = "timeline" if "timeline" in case else "slicer"
    else:
        name, tables, changed = TABLES[case]
        what = "timeline" if name.startswith("Native") else "slicer"
    given = {k: refreshes[k] for k in changed}

    def change(package):
        if case in TAKEN:
            getattr(package.sheet("Pivot"), f"remove_{what}")(name, given)
        else:
            getattr(package.book, f"set_{what}_tables")(name, tables, given)

    made = _package(data, change)
    assert _compared(pivot_slicer_edits.records(made)) == _compared(rows)
    if changed:  # a table that changes needs its refresh
        with pytest.raises(ValueError, match="needs its refresh"):
            given.clear() or _package(data, change)


def test_the_names_excel_gives():
    rows = _rows(ROWS, "add_names")
    (names,) = [r[2] for r in rows if r[0] == "names"]
    taken: set[str] = set()
    made = []
    for field in pivot_slicer_edits.NAMES[0][:4]:
        name = _slicer_parts.unique(_slicer_parts.cache_name(_slicer_parts.SLICER, field), taken)
        taken.add(name.casefold())
        made.append(name)
    assert sorted(made) == re.findall(r'name="([^"]*)"', names)
    assert _slicer_parts.unique("Slicer_Region", {"slicer_region"}) == "Slicer_Region1"
    assert _slicer_parts.unique("Region", {"region", "region 1"}, " ") == "Region 2"


def _first(case: str = "add_off"):
    data, rows, refreshes = _excel(case)
    return data, refreshes[PT], _box(rows, "Product" if case == "add_off" else "Date")


def test_settings_given_are_written():
    data, refresh, box = _first()
    given = []

    def add(package):
        given.append(package.sheet("Pivot").add_slicer(
            "Product", [PT], {PT: refresh}, box=box, name="Mine & yours", caption="", style="S",
            column_count=3, row_height=20, sort_order="descending", cross_filter="none",
            show_missing=False,
        ))  # fmt: skip

    made = _package(data, add)
    with xlio.open(io.BytesIO(made)) as book:
        (slicer,), (cache,) = book["Pivot"].slicers, book.slicer_caches
        assert [slicer] == given
        assert slicer == xlio.Slicer("Mine & yours", "Slicer_Product", "", 20.0, 3, style="S")
        assert (cache.sort_order, cache.cross_filter, cache.show_missing) == (
            "descending", "none", False)  # fmt: skip
        values = [book["Pivot"].pivot_tables[0].cache.fields[1].items[i.index] for i in cache.items]
        assert values == [None, "pear", "cherry", "banana", "Apple"]
    removed = _package(made, lambda p: p.sheet("Pivot").remove_slicer(
        "mine & yours", {PT: _bare(data)}))  # fmt: skip
    with xlio.open(io.BytesIO(removed)) as book:
        assert book["Pivot"].slicers == ()
        assert book.slicer_caches == ()
        assert book["Pivot"].drawing is None


def _bare(data: bytes) -> PivotRefresh:
    return _state(data)[PT]


def test_additions_refused():
    data, refresh, box = _first()
    copied = _package(data, lambda p: p.sheet("Pivot").add_slicer(
        "Product", [PT], {PT: refresh}, box=box))  # fmt: skip

    def slicer(field="Product", tables=(PT,), given=None, **more):
        return lambda p: p.sheet("Pivot").add_slicer(
            field, tables, {PT: refresh} if given is None else given, box=box, **more
        )

    for start, change, match in (
        (data, slicer("No"), "no field 'No' with records"),
        (data, slicer(tables=()), "one pivot table at least"),
        (data, slicer(given={}), "needs its refresh"),
        (data, slicer(column_count=0), "one column of buttons"),
        (copied, slicer(), "has a slicer already"),
        (copied, slicer("Code", name="product"), "named 'product' is in the workbook"),
        (data, lambda p: p.sheet("Pivot").add_timeline("Product", [PT], {PT: refresh}, box=box),
         "other values than dates"),
        (data, lambda p: (slicer()(p), slicer("Code")(p)), "save the package first"),
    ):  # fmt: skip
        with pytest.raises(ValueError, match=match):
            _package(start, change)
    for change in (slicer(tables=(("Pivot", "No"),)), lambda p: p.sheet("Pivot").remove_slicer("R"),
                   lambda p: p.book.set_slicer_tables("Slicer_No", ())):  # fmt: skip
        with pytest.raises(KeyError):
            _package(data, change)


def test_a_second_slicer_on_a_tables_field_is_refused():
    data, _, refreshes = _excel("connect_other")
    with pytest.raises(ValueError, match="has the slicer 'Slicer_Region1' on the field already"):
        _package(data, lambda p: p.book.set_slicer_tables(
            "Slicer_Region", (PT, COPY), {COPY: refreshes[COPY]}))  # fmt: skip


def test_choices_refused():
    data = _before("all")
    refreshes = _state(data)
    for items, match in (([], "no item chosen"), (["No"], "has no item 'No'")):
        with pytest.raises(ValueError, match=match):
            _edited(data, lambda b, i=items: b.set_slicer_items("Slicer_Region", i, refreshes))
    days = (datetime.datetime(2024, 3, 2), datetime.datetime(2024, 3, 1))
    timeline = _before("timeline")
    with pytest.raises(ValueError, match="back to"):
        _edited(timeline, lambda b: b.set_timeline_selection(
            "NativeTimeline_Date", days, _state(timeline)))  # fmt: skip
