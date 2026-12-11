"""Slicers and timelines: their caches (workbook parts) and the views on a sheet.

Read as the file stores them. A slicer cache's items decide which items the pivot tables it names
show; a timeline cache's selection is the date filter of the tables it names. A cache over a data
model (``olap``) is listed, its selection kept in ``unparsed``.
"""

from __future__ import annotations

import datetime
import xml.etree.ElementTree as ET
from collections.abc import Mapping
from dataclasses import dataclass
from typing import Literal, overload

from xlio._cells import unescape
from xlio._types import Unparsed, choice, finite, flag, integer, local, unsigned

EMU_PER_POINT = 12700

SlicerSort = Literal["ascending", "descending"]
CrossFilter = Literal["none", "showItemsWithDataAtTop", "showItemsWithNoData"]
TimelineFilter = Literal["dateBetween", "unknown"]
_SORTS: tuple[SlicerSort, ...] = ("ascending", "descending")
_CROSS: tuple[CrossFilter, ...] = ("none", "showItemsWithDataAtTop", "showItemsWithNoData")


@dataclass(frozen=True, slots=True)
class SlicerItem:
    """An item of a slicer cache (``i``).

    Attributes:
        index: The item of the pivot cache's field it stands for, an index into that field's
            shared items (``x``).
        selected: Chosen, so the tables show it (``s``). A cache with no item chosen filters
            nothing, as with all chosen.
        no_data: No record holds it under the other slicers' and timelines' filters (``nd``).
    """

    index: int
    selected: bool = False
    no_data: bool = False


@dataclass(frozen=True, slots=True)
class SlicerCache:
    """A slicer cache (``slicerCacheDefinition``): a field's items chosen, for pivot tables.

    Attributes:
        name: Its name (``Slicer_Region``), a defined name of the workbook too.
        source_name: The pivot cache field it filters, by name (``sourceName``).
        pivot_cache_id: The pivot cache it reads, by ``PivotCache.pivot_cache_id``
            (``pivotCacheId``; not ``cacheId``), or ``None`` (a table's slicer).
        tables: The pivot tables it filters, each the sheet's name and the table's.
        items: The field's items, in the order the slicer shows them.
        sort_order: How it sorts them (``sortOrder``).
        cross_filter: How it shows items without data (``crossFilter``): last and marked, marked
            in their places, or not marked (``none``).
        show_missing: Items gone from the source are shown (``showMissing``).
        olap: Over a data model; its items and selection are not modeled.
        part: Its part.
        unparsed: Its elements not modeled (a table's slicer is one in ``extLst``; a data
            model's ``olap``; a connection to a sheet the workbook lacks).
        custom_list_sort: "Use Custom Lists when sorting" (``customListSort``).
        hide_items_with_no_data: "Hide items with no data" (the ``x15`` extension
            ``slicerCacheHideItemsWithNoData``).
    """

    name: str
    source_name: str
    pivot_cache_id: int | None
    tables: tuple[tuple[str, str], ...] = ()
    items: tuple[SlicerItem, ...] = ()
    sort_order: SlicerSort = "ascending"
    cross_filter: CrossFilter = "showItemsWithDataAtTop"
    show_missing: bool = True
    olap: bool = False
    part: str = ""
    unparsed: tuple[Unparsed, ...] = ()
    custom_list_sort: bool = True
    hide_items_with_no_data: bool = False


@dataclass(frozen=True, slots=True)
class Slicer:
    """A slicer on a sheet (``slicer``): a view of a slicer cache.

    Its shape, of the same name, is in the sheet's drawing.

    Attributes:
        name: Its name.
        cache: The slicer cache it shows, by name.
        caption: The text of its header, or ``None``.
        row_height: The height of its buttons in points, as Excel shows it; the file stores it
            in EMUs (``rowHeight``, 12,700 to the point). 0 when not written.
        column_count: Its buttons' columns (``columnCount``).
        level: The level of a data model's hierarchy it shows.
        style: Its slicer style's name, or ``None`` (the workbook's default).
        show_header: "Display header" (``showCaption``).
    """

    name: str
    cache: str
    caption: str | None = None
    row_height: float = 0
    column_count: int = 1
    level: int = 0
    style: str | None = None
    show_header: bool = True


@dataclass(frozen=True, slots=True)
class TimelineCache:
    """A timeline cache (``timelineCacheDefinition``): a range of dates chosen, for pivot tables.

    Attributes:
        name: Its name (``NativeTimeline_Date``), a defined name of the workbook too.
        source_name: The pivot cache field it filters, by name (``sourceName``).
        pivot_cache_id: The pivot cache it reads, by ``PivotCache.pivot_cache_id``, or
            ``None``.
        tables: The pivot tables it filters, each the sheet's name and the table's.
        filter_type: ``dateBetween`` with a selection, ``unknown`` without one.
        selection: The first and last day chosen, both inclusive, or ``None``.
        bounds: The dates the timeline runs between, or ``None``.
        part: Its part.
        unparsed: Its elements not modeled.
    """

    name: str
    source_name: str
    pivot_cache_id: int | None
    tables: tuple[tuple[str, str], ...] = ()
    filter_type: TimelineFilter = "unknown"
    selection: tuple[datetime.datetime, datetime.datetime] | None = None
    bounds: tuple[datetime.datetime, datetime.datetime] | None = None
    part: str = ""
    unparsed: tuple[Unparsed, ...] = ()


@dataclass(frozen=True, slots=True)
class Timeline:
    """A timeline on a sheet (``timeline``): a view of a timeline cache.

    Its shape, of the same name, is in the sheet's drawing.

    Attributes:
        name: Its name.
        cache: The timeline cache it shows, by name.
        caption: The text of its header, or ``None``.
        level: The periods it shows: 0 years, 1 quarters, 2 months, 3 days.
        selection_level: The periods its selection was made in, likewise (``selectionLevel``).
        scroll_position: The date it is scrolled to, or ``None``.
        style: Its timeline style's name, or ``None`` (the workbook's default).
        show_header: The header shown (``showHeader``).
        show_selection_label: The label of the dates chosen shown (``showSelectionLabel``).
        show_time_level: The choice of periods shown (``showTimeLevel``).
        show_scrollbar: The scrollbar shown (``showHorizontalScrollbar``).
    """

    name: str
    cache: str
    caption: str | None = None
    level: int = 0
    selection_level: int = 0
    scroll_position: datetime.datetime | None = None
    style: str | None = None
    show_header: bool = True
    show_selection_label: bool = True
    show_time_level: bool = True
    show_scrollbar: bool = True


@overload
def _x(text: str) -> str: ...
@overload
def _x(text: str | None) -> str | None: ...
def _x(text: str | None) -> str | None:
    """A text attribute with its ``_xHHHH_`` escapes decoded, as a pivot cache's are."""
    return None if text is None else unescape(text)


def _date(text: str | None) -> datetime.datetime | None:
    if text is None:
        return None
    try:
        return datetime.datetime.fromisoformat(text)
    except ValueError:
        return None


def _span(element: ET.Element) -> tuple[datetime.datetime, datetime.datetime] | None:
    start, end = _date(element.get("startDate")), _date(element.get("endDate"))
    return (start, end) if start is not None and end is not None else None


def _tables(
    element: ET.Element, sheets: Mapping[int, str], root: str, unparsed: list[Unparsed]
) -> tuple[tuple[str, str], ...]:
    """The pivot tables a cache names, ``tabId`` (a ``sheetId``) resolved to the sheet's name."""
    out = []
    for t in element:
        sheet = sheets.get(unsigned(t.get("tabId"), 0))
        if local(t.tag) != "pivotTable" or sheet is None:
            unparsed.append(Unparsed(f"{root}/pivotTables/{local(t.tag)}", t))
        else:
            out.append((sheet, _x(t.get("name", ""))))
    return tuple(out)


def read_slicer_cache(root: ET.Element, part: str, sheets: Mapping[int, str]) -> SlicerCache:
    """A slicer cache part's root element; ``sheets``: the sheets' names by ``sheetId``."""
    tables: tuple[tuple[str, str], ...] = ()
    items: list[SlicerItem] = []
    unparsed: list[Unparsed] = []
    cache_id = None
    sort: SlicerSort = "ascending"
    cross: CrossFilter = "showItemsWithDataAtTop"
    show_missing, olap, lists, hides = True, False, True, False
    for child in root:
        name = local(child.tag)
        if name == "pivotTables":
            tables = _tables(child, sheets, "slicerCacheDefinition", unparsed)
            continue
        if name == "extLst":
            held = [[local(e.tag) for e in ext] for ext in child]
            hides = hides or ["slicerCacheHideItemsWithNoData"] in held
            if all(e == ["slicerCacheHideItemsWithNoData"] for e in held):
                continue
        if name != "data":
            unparsed.append(Unparsed(f"slicerCacheDefinition/{name}", child))
            continue
        for data in child:
            if local(data.tag) != "tabular":
                olap = olap or local(data.tag) == "olap"
                cache_id = integer(data.get("pivotCacheId"))
                unparsed.append(Unparsed(f"slicerCacheDefinition/data/{local(data.tag)}", data))
                continue
            cache_id = integer(data.get("pivotCacheId"))
            sort = choice(data.get("sortOrder"), _SORTS, "ascending")
            cross = choice(data.get("crossFilter"), _CROSS, "showItemsWithDataAtTop")
            show_missing = flag(data.get("showMissing"), True)
            lists = flag(data.get("customListSort"), True)
            for c in data:
                if local(c.tag) != "items":
                    unparsed.append(Unparsed(f"slicerCacheDefinition/tabular/{local(c.tag)}", c))
                    continue
                items += [
                    SlicerItem(unsigned(i.get("x"), 0), flag(i.get("s"), False),
                               flag(i.get("nd"), False))
                    for i in c if local(i.tag) == "i"
                ]  # fmt: skip
    return SlicerCache(root.get("name", ""), _x(root.get("sourceName", "")), cache_id, tables,
                       tuple(items), sort, cross, show_missing, olap, part,
                       tuple(unparsed), lists, hides)  # fmt: skip


def read_timeline_cache(root: ET.Element, part: str, sheets: Mapping[int, str]) -> TimelineCache:
    """A timeline cache part's root element; ``sheets``: the sheets' names by ``sheetId``."""
    tables: tuple[tuple[str, str], ...] = ()
    unparsed: list[Unparsed] = []
    cache_id = None
    kind: TimelineFilter = "unknown"
    selection = bounds = None
    for child in root:
        name = local(child.tag)
        if name == "pivotTables":
            tables = _tables(child, sheets, "timelineCacheDefinition", unparsed)
        elif name == "state":
            cache_id = integer(child.get("pivotCacheId"))
            kind = choice(child.get("filterType"), ("dateBetween", "unknown"), "unknown")
            for c in child:
                if local(c.tag) == "selection":
                    selection = _span(c)
                elif local(c.tag) == "bounds":
                    bounds = _span(c)
                else:
                    unparsed.append(Unparsed(f"timelineCacheDefinition/state/{local(c.tag)}", c))
        else:
            unparsed.append(Unparsed(f"timelineCacheDefinition/{name}", child))
    return TimelineCache(root.get("name", ""), _x(root.get("sourceName", "")), cache_id, tables,
                         kind, selection, bounds, part, tuple(unparsed))  # fmt: skip


def read_slicers(root: ET.Element) -> list[Slicer]:
    """The slicers of a ``slicers`` part."""
    return [
        Slicer(
            s.get("name", ""),
            s.get("cache", ""),
            _x(s.get("caption")),
            finite(s.get("rowHeight"), 0) / EMU_PER_POINT,
            unsigned(s.get("columnCount"), 1),
            unsigned(s.get("level"), 0),
            s.get("style"),
            flag(s.get("showCaption"), True),
        )
        for s in root
        if local(s.tag) == "slicer"
    ]


def read_timelines(root: ET.Element) -> list[Timeline]:
    """The timelines of a ``timelines`` part."""
    return [
        Timeline(
            t.get("name", ""),
            t.get("cache", ""),
            _x(t.get("caption")),
            unsigned(t.get("level"), 0),
            unsigned(t.get("selectionLevel"), 0),
            _date(t.get("scrollPosition")),
            t.get("style"),
            flag(t.get("showHeader"), True),
            flag(t.get("showSelectionLabel"), True),
            flag(t.get("showTimeLevel"), True),
            flag(t.get("showHorizontalScrollbar"), True),
        )
        for t in root
        if local(t.tag) == "timeline"
    ]
