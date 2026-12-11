"""Slicers and timelines in a pivot refresh: what their caches do to the tables, and hold after.

A slicer cache decides which items of its field the tables it names show, a timeline cache which
dates; a refresh reads both, and rewrites the slicers' items and the timelines' bounds (captures
``pivot_slicers`` and ``pivot_slicer_states``, both platforms).
"""

from __future__ import annotations

import dataclasses
import datetime
import re
from collections.abc import Mapping, Sequence
from typing import Any, NamedTuple
from xml.sax.saxutils import escape

from xlio._collate import slicer_order
from xlio._pivot import CacheField, PivotItem, PivotTable
from xlio._pivot_change import with_attributes
from xlio._pivot_filters import BLOCK, FILTER, kind_of
from xlio._pivot_members import field_items, is_grouped, record_items
from xlio._pivot_write import PivotRefresh, chosen_items, identity, serial
from xlio._slicers import SlicerCache, SlicerItem, TimelineCache


class Member(NamedTuple):
    """A pivot table refreshed, with the slicer and timeline caches of its pivot cache."""

    sheet: str
    table: PivotTable
    refresh: PivotRefresh


def _named(cache: SlicerCache | TimelineCache, member: Member) -> bool:
    key = (member.sheet.casefold(), member.table.name.casefold())
    return any((s.casefold(), t.casefold()) == key for s, t in cache.tables)


def filters_table(cache: TimelineCache, sheet: str, table: PivotTable) -> bool:
    """Whether the timeline cache names the pivot table."""
    key = (sheet.casefold(), table.name.casefold())
    return any((s.casefold(), t.casefold()) == key for s, t in cache.tables)


def driven_fields(
    sheet: str, table: PivotTable, caches: Sequence[SlicerCache | TimelineCache]
) -> frozenset[str]:
    """The fields of a table a slicer or a timeline chooses items of."""
    member = Member(sheet, table, None)  # type: ignore[arg-type]
    return frozenset(c.source_name for c in caches if _named(c, member))


def _field(cache: SlicerCache | TimelineCache, member: Member) -> CacheField:
    found = next((f for f in member.table.cache.fields if f.name == cache.source_name), None)
    if found is None:
        raise ValueError(f"{cache.name!r} filters a field its pivot cache lacks")
    return found


def _selection(
    cache: SlicerCache, old: Sequence[Any], shared: Sequence[Any], present: set[Any]
) -> dict[Any, bool]:
    """Whether each shared item is chosen after the refresh.

    With every item chosen, or none, all are. Otherwise an item keeps its choice while a record
    holds it; one new, and one gone, is not chosen; with every item chosen gone, all are.
    """
    before = {identity(old[i.index]): i.selected for i in cache.items if i.index < len(old)}
    keys = [identity(v) for v in shared]
    chosen = {key: key in present and before.get(key, False) for key in keys}
    if all(before.values()) or not any(chosen.values()):
        return dict.fromkeys(keys, True)
    return chosen


def _with_selection(member: Member, name: str, chosen: dict[Any, bool]) -> Member:
    """The member's refresh with the slicer's choice on the field's items.

    Raises:
        ValueError: The refresh shows or hides an item against the slicer.
    """
    items = member.refresh.items.get(name)
    if items is None:
        raise ValueError(f"the refresh gives no items for field {name!r}, which a slicer filters")
    out: list[PivotItem] = []
    for item in items:
        if item.type == "data":
            hidden = not chosen.get(identity(item.value), True)
            if item.hidden != hidden and not item.missing:
                raise ValueError(
                    f"the refresh's item {item.value!r} of field {name!r} is "
                    f"{'hidden' if item.hidden else 'shown'} against its slicer's choice "
                    "(Workbook.slicer_caches), which Excel refreshes by"
                )
            out.append(dataclasses.replace(item, hidden=hidden))
        else:
            out.append(item)
    refresh = dataclasses.replace(member.refresh, items={**member.refresh.items, name: out})
    return member._replace(refresh=refresh)


def _passing(
    member: Member, own: str, slicers: Sequence[SlicerCache], timelines: Sequence[TimelineCache]
) -> list[bool]:
    """Which records pass a table's filters, those on the field ``own`` left out.

    The items hidden and the page items chosen, and a timeline's dates, which count only while
    no slicer is on the timeline's field (captures ``pivot_slicers``, case
    ``timeline_own_slicer``).

    Raises:
        ValueError: A filter xlio does not compute.
    """
    table, refresh = member.table, member.refresh
    source = refresh.source
    count = len(next(iter(source.values()), ()))
    keep = [True] * count
    pages = {
        table.fields[p.field].name: position
        for p, position in zip(table.page_fields, chosen_items(table, refresh), strict=True)
    }
    for name, items in refresh.items.items():
        data = [i for i in items if i.type == "data"]
        position = pages.get(name)
        if position is not None:
            out = {identity(i.value) for k, i in enumerate(data) if k != position}
        else:
            out = {identity(i.value) for i in data if i.hidden}
        if name == own or not out:
            continue
        column = record_items(table.cache, refresh, name)
        keep = [k and identity(v) not in out for k, v in zip(keep, column, strict=True)]
    sliced = {s.source_name for s in slicers if _named(s, member)}
    spans = {t.source_name: t.selection for t in timelines if _named(t, member)}
    for name, flags in _filtered(member, frozenset(spans)).items():
        if name != own:
            keep = [k and kept for k, kept in zip(keep, flags, strict=True)]
    for name, span in spans.items():
        if name == own or name in sliced or span is None:
            continue
        start, end = span[0].date(), span[1].date()
        keep = [k and isinstance(v, datetime.datetime) and start <= v.date() <= end
                for k, v in zip(keep, source[name], strict=True)]  # fmt: skip
    return keep


def _filtered(member: Member, timed: frozenset[str]) -> dict[str, Sequence[bool]]:
    """Which records each field's label and date filters keep, a timeline's left out.

    A filter by value or Top 10 marks no slicer's items, beside another of its field or not, nor
    does one on a field on no axis, which applies nothing (captures ``pivot_slicer_filters``,
    ``pivot_two_filters``, both platforms).

    Raises:
        ValueError: The refresh does not say.
    """
    table, given = member.table, member.refresh.kept_records
    count = len(next(iter(member.refresh.source.values()), ()))
    out: dict[str, Sequence[bool]] = {}
    for f in table.filters:
        name = table.cache.fields[f.field].name
        if kind_of(f.filter_type) == "value" or (f.filter_type == "dateBetween" and name in timed):
            continue
        if name not in given:
            if table.fields[f.field].axis is None:
                continue
            raise ValueError(f"a slicer beside a filter of the field {name!r} by {f.filter_type}: "
                             "the refresh needs the records it keeps (kept_records)")  # fmt: skip
        if len(given[name]) != count:
            raise ValueError(f"the refresh's kept_records of field {name!r} are not one a record")
        out[name] = given[name]
    return out


def _items(
    cache: SlicerCache,
    chosen: dict[Any, bool],
    shared: Sequence[Any],
    tables: Sequence[Member],
    slicers: Sequence[SlicerCache],
    timelines: Sequence[TimelineCache],
    order: Sequence[int],
) -> tuple[SlicerItem, ...]:
    """The slicer cache's items after the refresh: sorted, those without data marked and last.

    An item has data where a record of it passes the other filters of one of the slicer's tables.
    A calculated item has, and beside one on another field of the table every item has (capture
    ``pivot_calc_items``). A slicer on no table marks none.
    """
    name = cache.source_name
    held: set[Any] = set()
    marks = cache.cross_filter != "none" and bool(tables)
    if marks:
        for member in tables:
            fields = member.table.cache.fields
            if any(fields[c.field].name != name for c in member.table.calculated_items):
                held |= {identity(v) for v in shared}
                continue
            held |= {identity(c.name) for c in member.table.calculated_items}
            keep = _passing(member, name, slicers, timelines)
            column = record_items(member.table.cache, member.refresh, name)
            held |= {identity(v) for k, v in zip(keep, column, strict=True) if k}
    items = [
        SlicerItem(k, chosen[identity(shared[k])], marks and identity(shared[k]) not in held)
        for k in order
    ]
    if cache.cross_filter == "showItemsWithDataAtTop":
        items.sort(key=lambda i: i.no_data)
    return tuple(items)


def _bounds(dates: Sequence[datetime.datetime]) -> tuple[datetime.datetime, datetime.datetime]:
    """A timeline's bounds: whole years around the pivot cache field's dates.

    The last one counted as the cache's ``maxDate`` writes it, a whole day's as the day after.
    """
    last = max(dates)
    if last == datetime.datetime(last.year, last.month, last.day):
        last += datetime.timedelta(days=1)
    return datetime.datetime(min(dates).year, 1, 1), datetime.datetime(last.year + 1, 1, 1)


class Driven(NamedTuple):
    """What a refresh makes of its tables and of the slicer and timeline caches."""

    members: list[Member]
    slicers: list[SlicerCache]
    timelines: list[TimelineCache]


def _page_item(member: Member, name: str, chosen: dict[Any, bool]) -> bool:
    """Whether the field ``name`` is a page field with one item chosen, its slicer's.

    Raises:
        ValueError: The slicer's choice is another, or the item left the source: Excel then
            shows all, so the refresh's ``page_items`` needs ``None`` for the field.
    """
    table = member.table
    page = next((p for p in table.page_fields if table.fields[p.field].name == name), None)
    position = None if page is None else member.refresh.page_items.get(name, page.item)
    if position is None:
        return False
    data = [i for i in member.refresh.items.get(name, ()) if i.type == "data"]
    item = data[position] if position < len(data) else None
    if item is None or [k for k, v in chosen.items() if v] != [identity(item.value)]:
        raise ValueError(f"the page field {name!r} with an item chosen that its slicer does not "
                         "choose alone, or that left the source: Excel then shows what the slicer "
                         "does (PivotRefresh.page_items: None)")  # fmt: skip
    return True


def _slicer_after(
    slicer: SlicerCache, members: list[Member]
) -> tuple[dict[Any, bool], Sequence[Any]]:
    """The slicer's choice and its field's shared items after the refresh, laid on its tables."""
    name = slicer.source_name
    field = _field(slicer, members[0])
    mine = [k for k, m in enumerate(members) if _named(slicer, m)]
    given: list[Sequence[Any]] = [
        m.refresh.shared_items[name] for m in members if name in m.refresh.shared_items
    ]
    groups = [m.refresh.groups[name].items for m in members if name in m.refresh.groups]
    if groups:
        given = list(groups)
    if not given:
        raise ValueError(f"the refresh gives no shared items for field {name!r}, which a slicer "
                         "filters")  # fmt: skip
    if not mine and not all(i.selected for i in slicer.items):
        raise ValueError(f"the slicer {slicer.name!r}, its items chosen, filters no pivot table "
                         "(not captured)")  # fmt: skip
    present = {identity(v) for v in (
        given[0] if groups else members[0].refresh.source[name])}  # fmt: skip
    present |= {identity(c.name) for c in members[0].table.calculated_items
                if members[0].table.cache.fields[c.field].name == name}  # fmt: skip
    chosen = _selection(slicer, field_items(field), given[0], present)
    for k in mine:
        if not _page_item(members[k], name, chosen):
            members[k] = _with_selection(members[k], name, chosen)
    return chosen, given[0]


def driven(
    members: Sequence[Member],
    slicers: Sequence[SlicerCache],
    timelines: Sequence[TimelineCache],
    platform: str,
    beside: frozenset[tuple[str, str]] = frozenset(),
    refreshes: bool = True,
    marks_left: frozenset[str] = frozenset(),
) -> Driven:
    """The refreshes of the tables on one pivot cache, and its slicers and timelines after them.

    Args:
        members: Every table on the cache, with its refresh.
        slicers: The cache's slicer caches.
        timelines: Its timeline caches.
        platform: Whose order of text sorts the slicers' items.
        beside: The cache's tables that are left alone, by sheet and name, which stay connected.
        refreshes: The cache is refreshed, which moves the timelines' bounds.
        marks_left: The slicer caches, by name, whose items keep their order and marks.

    Raises:
        ValueError: A refresh that shows an item against a slicer, or a shape not captured.
    """
    members = list(members)
    kept = frozenset((s.casefold(), t.casefold()) for s, t in beside)

    def connected(cache: SlicerCache | TimelineCache) -> tuple[tuple[str, str], ...]:
        here = {(m.sheet.casefold(), m.table.name.casefold()) for m in members}
        return tuple(k for k in cache.tables
                     if (k[0].casefold(), k[1].casefold()) in here | kept)  # fmt: skip

    # one an edit leaves on none of the tables it changes keeps its items
    idle = {s.name for s in slicers if not refreshes and not any(_named(s, m) for m in members)}
    choices = [None if s.name in idle else _slicer_after(s, members) for s in slicers]
    after = []
    for slicer, choice in zip(slicers, choices, strict=True):
        if choice is None:
            after.append(dataclasses.replace(slicer, tables=connected(slicer)))
            continue
        chosen, shared = choice
        tables = [m for m in members if _named(slicer, m)]
        order = slicer_order(shared, platform, descending=slicer.sort_order == "descending",
                             lists=slicer.custom_list_sort)  # fmt: skip
        if slicer.name in marks_left:
            items = tuple(dataclasses.replace(i, selected=chosen[identity(shared[i.index])])
                          for i in slicer.items)  # fmt: skip
        else:
            items = _items(slicer, chosen, shared, tables, slicers, timelines, order)
        after.append(dataclasses.replace(slicer, items=items, tables=connected(slicer)))
    bounded = []
    for timeline in timelines:
        field = _field(timeline, members[0])
        names = connected(timeline)
        if not names and refreshes:
            raise ValueError(f"the timeline {timeline.name!r} filters no pivot table (not "
                             "captured)")  # fmt: skip
        if is_grouped(field) and timeline.selection is not None:
            raise ValueError(f"a timeline's dates chosen on the grouped field {field.name!r} "
                             "(not captured)")  # fmt: skip
        dates = [v for v in members[0].refresh.source.get(field.name, ())
                 if isinstance(v, datetime.datetime)]  # fmt: skip
        bounds = _bounds(dates) if dates and refreshes else timeline.bounds
        bounded.append(dataclasses.replace(timeline, bounds=bounds, tables=names))
    return Driven(members, after, bounded)


# The parts ------------------------------------------------------------------------------------


def connected(
    data: bytes,
    before: SlicerCache | TimelineCache,
    after: SlicerCache | TimelineCache,
    ids: Mapping[str, int],
) -> bytes:
    """The cache part naming the pivot tables ``after`` filters.

    A connection to a table of another pivot cache goes, as Excel drops it. ``ids``: the sheets'
    ``sheetId``, by name, casefolded, for a table not connected before.
    """
    kept = _kept(before, after)
    block = re.search(rb"<((?:\w+:)?)pivotTables\b[^>]*>(.*?)</\1pivotTables>", data, re.S)
    if block is None:
        if not after.tables:
            return data
        root = re.search(rb"<((?:\w+:)?)(?:slicer|timeline)CacheDefinition\b[^>]*>", data)
        if root is None:
            raise ValueError(f"the cache {before.name!r} is not as Excel writes it")
        empty = b"<" + root[1] + b"pivotTables></" + root[1] + b"pivotTables>"
        data = data[: root.end()] + empty + data[root.end() :]
        return connected(data, before, after, ids)
    if not after.tables:  # disconnected from them all
        return data[: block.start()] + data[block.end() :]
    tables = re.findall(rb"<(?:\w+:)?pivotTable\b[^>]*/>", block[2])
    had = {(s.casefold(), t.casefold()) for s, t in before.tables}
    new = [(s, t) for s, t in after.tables if (s.casefold(), t.casefold()) not in had]
    if len(kept) == len(tables) and not new:
        return data
    body = b"".join(tables[k] for k in kept)
    for s, t in new:
        body += _table_xml(block[1].decode(), ids[s.casefold()], t)
    return data[: block.start(2)] + body + data[block.end(2) :]


def _table_xml(prefix: str, sheet_id: int, name: str) -> bytes:
    named = escape(name, {'"': "&quot;"})
    return f'<{prefix}pivotTable tabId="{sheet_id}" name="{named}"/>'.encode()


def _kept(before: SlicerCache | TimelineCache, after: SlicerCache | TimelineCache) -> list[int]:
    left = {(s.casefold(), t.casefold()) for s, t in after.tables}
    return [k for k, (s, t) in enumerate(before.tables) if (s.casefold(), t.casefold()) in left]


_SETTINGS_ORDER = ("pivotCacheId", "sortOrder", "customListSort", "showMissing", "crossFilter")
_HIDE = "{470722E0-AACD-4C17-9CDC-17EF765DBC7E}"


def _settings(before: SlicerCache, after: SlicerCache) -> dict[str, str | None]:
    """The attributes of the Slicer Settings dialog that differ (``pivot_slicer_settings``)."""
    out: dict[str, str | None] = {}
    if before.sort_order != after.sort_order:
        out["sortOrder"] = None if after.sort_order == "ascending" else after.sort_order
    if before.custom_list_sort != after.custom_list_sort:
        out["customListSort"] = None if after.custom_list_sort else "0"
    if before.show_missing != after.show_missing:
        out["showMissing"] = None if after.show_missing else "0"
    if before.cross_filter != after.cross_filter:
        marked = after.cross_filter == "showItemsWithDataAtTop"
        out["crossFilter"] = None if marked else after.cross_filter
    return out


def _hiding(data: bytes, hides: bool) -> bytes:
    """The cache part with "Hide items with no data", an extension of its own, or without."""
    data = re.sub(rb"<(?:\w+:)?extLst\s*/>", b"", data)
    end = data.rindex(b"</")
    lists = [m for m in re.finditer(rb"<((?:\w+:)?)extLst\b[^>]*>(.*?)</\1extLst>", data, re.S)
             if m.end() == end]  # fmt: skip
    if not hides:
        if not lists:
            return data
        (held,) = lists
        ours = (
            rb'<(?:\w+:)?ext\b[^>]*\buri="%s"[^>]*>.*?</(?:\w+:)?ext>' % re.escape(_HIDE).encode()
        )
        body = re.sub(ours, b"", held[2], flags=re.S)
        if not body.strip():
            return data[: held.start()] + data[held.end() :]
        return data[: held.start(2)] + body + data[held.end(2) :]
    entry = (
        f'<x:ext uri="{_HIDE}" xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">'
        "<x15:slicerCacheHideItemsWithNoData/></x:ext>"
    ).encode()
    if lists:
        at = lists[0].end(2)
        return data[:at] + entry + data[at:]
    return data[:end] + b"<extLst>" + entry + b"</extLst>" + data[end:]


def slicer_xml(
    data: bytes, before: SlicerCache, after: SlicerCache, ids: Mapping[str, int]
) -> bytes:
    """The slicer cache part as Excel writes it after a refresh or an edit."""
    data = connected(data, before, after, ids)
    found = re.search(rb"<((?:\w+:)?)tabular\b[^>]*?(/?)>", data)
    if found is None:
        raise ValueError(f"the slicer cache {before.name!r} is not as Excel writes it")
    changes = _settings(before, after)
    if changes or before.hide_items_with_no_data != after.hide_items_with_no_data:
        end = -2 if found[2] else -1
        tag = with_attributes(found[0][:end], changes, _SETTINGS_ORDER) + found[0][end:]
        data = data[: found.start()] + tag + data[found.end() :]
        if before.hide_items_with_no_data != after.hide_items_with_no_data:
            data = _hiding(data, after.hide_items_with_no_data)
        return slicer_xml(data, after, after, ids)
    p = found[1].decode()
    body = "".join(
        f'<{p}i x="{i.index}"' + (' s="1"' if i.selected else "")
        + (' nd="1"' if i.no_data else "") + "/>"
        for i in after.items
    )  # fmt: skip
    items = f'<{p}items count="{len(after.items)}">{body}</{p}items>'.encode()
    if found[2]:  # no items stored: Excel fills them in
        return (data[: found.end() - 2] + b">" + items + b"</" + found[1] + b"tabular>"
                + data[found.end() :])  # fmt: skip
    old = re.compile(rb"<(?:\w+:)?items\b[^>]*?(?:/>|>.*?</(?:\w+:)?items>)", re.S)
    m = old.search(data, found.end())
    if m is None:
        return data[: found.end()] + items + data[found.end() :]
    return data[: m.start()] + items + data[m.end() :]


def timeline_xml(
    data: bytes, before: TimelineCache, after: TimelineCache, ids: Mapping[str, int]
) -> bytes:
    """The timeline cache part as Excel writes it: its bounds moved, its dates as chosen."""
    data = connected(data, before, after, ids)
    if after.selection != before.selection:
        data = re.sub(rb"<(?:\w+:)?selection\b[^>]*/>", b"", data, count=1)
        state = re.search(rb"<((?:\w+:)?)state\b[^>]*>", data)
        if state is None:
            raise ValueError(f"the timeline cache {before.name!r} is not as Excel writes it")
        kind = b"unknown" if after.selection is None else b"dateBetween"
        head = re.sub(rb'(\sfilterType=)"[^"]*"', rb'\1"' + kind + b'"', state[0])
        if after.selection is not None:
            first, last = (d.isoformat().encode() for d in after.selection)
            head += (b"<" + state[1] + b'selection startDate="' + first + b'" endDate="' + last
                     + b'"/>')  # fmt: skip
        data = data[: state.start()] + head + data[state.end() :]
    if after.bounds is None:
        return data
    start, end = (b.isoformat().encode() for b in after.bounds)
    return re.sub(
        rb'(<(?:\w+:)?bounds\b)[^>]*?/>',
        rb'\1 startDate="' + start + rb'" endDate="' + end + rb'"/>', data, count=1,
    )  # fmt: skip


_X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"


def date_filters(
    data: bytes,
    table: PivotTable,
    timelines: Sequence[TimelineCache],
    sliced: frozenset[str],
    date1904: bool,
    moves: bool = True,
) -> bytes:
    """The table's definition with its timelines' filters, as a refresh rewrites them.

    Each is the timeline's dates, whatever the table held, and goes where the timeline has none
    chosen. Its id moves on by two, by one where its field is on an axis or has a slicer.

    Args:
        data: The table's definition, refreshed.
        table: The table as stored.
        timelines: The timeline caches that filter it.
        sliced: The fields its slicers filter.
        date1904: The workbook's dates count from 1904.
        moves: The ids of the filters it held move, as in a refresh.
    """
    if not timelines:
        return data
    data = re.sub(rb'(<pivotTableDefinition\b[^>]*\sminRefreshableVersion=")[0-4]"', rb'\g<1>5"',
                  data, count=1)  # fmt: skip
    block = BLOCK.search(data)
    stored = [m[0] for m in FILTER.finditer(block[1] or b"")] if block is not None else []
    filters: list[bytes | None] = list(stored)
    for timeline in timelines:
        k = next(i for i, f in enumerate(table.cache.fields) if f.name == timeline.source_name)
        places = [
            i for i, f in enumerate(table.filters)
            if f.field == k and f.filter_type == "dateBetween"
        ]  # fmt: skip
        if timeline.selection is None:
            for i in places:
                filters[i] = None
            continue
        last = max((f.id or 0 for f in table.filters), default=0)
        number = (table.filters[places[0]].id or 0) if places else last
        if moves or not places:
            # its groups on an axis count as it does (capture pivot_grouped_slicers)
            on = timeline.source_name in sliced or any(
                table.fields[i].axis is not None
                for i, f in enumerate(table.cache.fields)
                if i == k or (f.group is not None and f.group.base == k)
            )
            number += 1 if on else 2
        new = _date_filter(timeline, k, number, date1904)
        if places:
            filters[places[0]] = new
        else:
            filters.append(new)
    kept = [f for f in filters if f is not None]
    made = b'<filters count="%d">' % len(kept) + b"".join(kept) + b"</filters>" if kept else b""
    if block is not None:
        return data[: block.start()] + made + data[block.end() :]
    style = re.search(rb"<pivotTableStyleInfo\b[^>]*/>", data)  # the element before filters
    if style is None:
        raise ValueError("a timeline on a pivot table without a style (not modeled yet)")
    return data[: style.end()] + made + data[style.end() :]


def page_fields(
    data: bytes, table: PivotTable, refresh: PivotRefresh, sliced: frozenset[str]
) -> bytes:
    """The table's definition with its page fields allowing the several items a slicer chose."""
    chosen = {
        p.field for p in table.page_fields
        if table.fields[p.field].name in sliced
        and any(i.hidden for i in refresh.items.get(table.fields[p.field].name, ()))
    }  # fmt: skip
    if not chosen:
        return data
    out, cursor = b"", 0
    for k, m in enumerate(re.finditer(rb"<pivotField\b[^>]*>", data)):
        if k in chosen:
            out += data[cursor : m.start()] + _several_items(m[0])
            cursor = m.end()
    return out + data[cursor:]


def _several_items(head: bytes) -> bytes:
    """A pivot field's start tag allowing several items."""
    if b"multipleItemSelectionAllowed=" in head:
        return re.sub(rb'(multipleItemSelectionAllowed=)"[^"]*"', rb'\1"1"', head)
    at = head.find(b" showAll=")
    if at < 0:
        at = len(head) - 1
    return head[:at] + b' multipleItemSelectionAllowed="1"' + head[at:]


def _date_filter(timeline: TimelineCache, field: int, number: int, date1904: bool) -> bytes:
    assert timeline.selection is not None
    start, end = (
        int(serial(datetime.datetime(d.year, d.month, d.day), date1904)) for d in timeline.selection
    )
    name = escape(timeline.source_name, {'"': "&quot;"})
    return (
        f'<filter fld="{field}" type="dateBetween" evalOrder="-1" id="{number}" name="{name}">'
        '<autoFilter ref="A1"><filterColumn colId="0"><customFilters and="1">'
        f'<customFilter operator="greaterThanOrEqual" val="{start}"/>'
        f'<customFilter operator="lessThanOrEqual" val="{end}"/></customFilters></filterColumn>'
        '</autoFilter><extLst><ext uri="{0605FD5F-26C8-4aeb-8148-2DB25E43C511}" '
        f'xmlns:x15="{_X15}"><x15:pivotFilter useWholeDay="1"/></ext></extLst></filter>'
    ).encode()
