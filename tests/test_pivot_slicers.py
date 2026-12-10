"""Pivot tables with slicers and timelines refreshed, as Excel refreshes them on both platforms
(captures ``pivot_slicers``, ``pivot_slicer_states``, ``pivot_slicer_filters``,
``pivot_two_filters``)."""

from __future__ import annotations

import ast
import dataclasses
import datetime
import io
import re
import xml.etree.ElementTree as ET
from collections.abc import Callable
from pathlib import Path
from typing import Any

import pytest
from capture import pivot_slicer_filters, pivot_slicer_states, pivot_slicers, pivot_two_filters

import xlio
import xlio.edit
from tests.test_pivot_refresh import _for_mac, _normal, _refresh_of, _resaved, _rows
from xlio._pivot import read_cache, read_pivot_table, read_records
from xlio.edit import PivotRefresh

CAPTURES = Path(__file__).parent / "captures"
Key = tuple[str, str]
D = datetime.datetime


def _before(suite: str, case: str) -> bytes:
    if suite == "pivot_slicer_states":
        return pivot_slicer_states.before(case)
    suites = {m.SUITE: m for m in (pivot_slicers, pivot_slicer_filters, pivot_two_filters)}
    return (suites[suite].FILES / f"{case}.before.xlsx").read_bytes()


def _value(text: str):
    error = re.fullmatch(r"ErrorCode\.(\w+)", text)
    return getattr(xlio.ErrorCode, error[1]) if error else ast.literal_eval(text)


def _captured(rows: list[list[str]], data: bytes) -> dict[Key, PivotRefresh]:
    """What Excel's refresh gave each table refreshed, by sheet and name.

    A table's hidden items are given as the computation leaves them: one gone from the source
    not hidden, which the slicer decides.
    """
    parts = {r[1]: r[2][r[2].index("<", 1) :].encode() for r in rows if r[0] == "part"}
    cells: dict[str, dict] = {}
    for r in rows:
        if r[0] == "cell":
            sheet, at = r[1].rsplit("!", 1)
            column, row = map(int, at.split(","))
            cells.setdefault(sheet, {})[row, column] = _value(r[2])
    caches = {}
    for name, xml in parts.items():
        if "pivotCacheDefinition" in name:
            cache = read_cache(ET.fromstring(xml), name, None)
            stream = io.BytesIO(parts[name.replace("Definition", "Records")])
            caches[name] = (cache, list(read_records(stream, "r", cache.fields, 1 << 20)))
    with xlio.open(io.BytesIO(data)) as book:
        stored = [(s.name, t) for s in book for t in s.pivot_tables]
        ids = {c.pivot_cache_id for c in (*book.slicer_caches, *book.timeline_caches)}
        drivers = (*book.slicer_caches, *book.timeline_caches)
    out = {}
    # a table's part after the refresh: the one of its name, or of its place among such
    tables: dict[str, list[ET.Element]] = {}
    for name in sorted(n for n in parts if "/pivotTable" in n):
        root = ET.fromstring(parts[name])
        tables.setdefault(root.get("name", ""), []).append(root)
    for sheet, table in sorted(stored, key=lambda s: s[1].part):
        root = tables[table.name].pop(0)
        if ids and table.cache.pivot_cache_id not in ids:
            continue  # another cache's, not refreshed
        cache, records = next(
            v for v in caches.values()
            if len(caches) == 1 or v[0].pivot_cache_id == table.cache.pivot_cache_id
        )  # fmt: skip
        after = read_pivot_table(root, "t", cache)
        driven = {c.source_name for c in drivers if (sheet, table.name) in c.tables
                  and c.source_name in {f.name for f in cache.fields}}  # fmt: skip
        refresh = _refresh_of(after, records, cells[sheet], driven)
        refresh = dataclasses.replace(refresh, items={
            n: [dataclasses.replace(i, hidden=i.hidden and not i.missing) for i in items]
            for n, items in refresh.items.items()
        })  # fmt: skip
        # a page item chosen, its slicer's, that left the source: Excel shows all
        names = [f.name for f in cache.fields]
        refresh = dataclasses.replace(refresh, page_items={
            names[p.field]: None
            for p, q in zip(table.page_fields, after.page_fields, strict=True)
            if p.item is not None and q.item is None
        })  # fmt: skip
        out[sheet, table.name] = refresh
    return out


def _refreshed(data: bytes, refreshes: dict[Key, PivotRefresh], platform: str) -> bytes:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data), platform=platform) as package:  # type: ignore[arg-type]
        if len(refreshes) == 1:
            (((sheet, name), refresh),) = refreshes.items()
            package.sheet(sheet).refresh_pivot(name, refresh)
        else:
            package.book.refresh_pivots(refreshes)
        package.save_to(out)
    return out.getvalue()


def _plain(rows: list[list[str]], case: str) -> list[str]:
    """Rows compared: revision ids and the cache's id left out, the parts by their folder; in
    ``kinds``, without the bounds of dates among numbers, where Excel writes times of day; beside
    a table on another cache, without that cache and its table's cells, which the refresh leaves."""
    out = []
    for kind, index, *rest in _for_mac(_normal(rows, case == "kinds")):
        if case in ("two_caches", "another_cache"):
            if kind == "cell" and int(index.split("!")[1].split(",")[0]) >= 8:
                continue
            if "pivotCacheDefinition" in index and "pivotCacheId=" not in rest[0]:
                continue
        text = re.sub(r'\s?xr10:uid="\{[^}]*\}"', "", "\t".join(rest))
        name = re.sub(r"\d+\.xml$", ".xml", index) if kind == "part" else index
        out.append("\t".join([kind, name, text]))
    return sorted(_resaved(out))


CASES = [
    *(("pivot_slicers", c) for c in pivot_slicers.CASES),
    *(("pivot_slicer_states", c) for c in pivot_slicer_states.NAMES),
    *(("pivot_slicer_filters", c) for c in pivot_slicer_filters.CASES),
    *(("pivot_two_filters", c) for c in pivot_two_filters.CASES),
]


KEEPS: dict[str, tuple[str, Callable[[Any], bool]]] = {
    "label_other": ("Region", lambda v: v == "South"),
    "label": ("Region", lambda v: "t" in v),
    "own_label": ("Region", lambda v: "t" in v),
    "dates": ("Date", lambda v: D(2024, 3, 1) <= v < D(2025, 1, 1)),
    "own_dates": ("Date", lambda v: D(2024, 3, 1) <= v < D(2025, 1, 1)),
    "label_value": ("Region", lambda v: "o" not in v),
    "label_top": ("Region", lambda v: "o" not in v),
    "dates_top": ("Date", lambda v: D(2024, 3, 1) <= v < D(2025, 1, 1)),
    "own": ("Region", lambda v: "o" not in v),
}
"""The cases filtered by label or date: the field, and the values the filter keeps."""


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(("suite", "case"), CASES)
def test_refreshed_as_excel_refreshes_it(suite, case, platform):
    """Every part (cache, records, tables, slicer and timeline caches) and cell."""
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / f"{suite}.tsv", case)
    data = _before(suite, case)
    refreshes = _captured(rows, data)
    if case in KEEPS:
        name, keeps = KEEPS[case]
        with pytest.raises(ValueError, match=f"a filter of the field '{name}' by"):
            _refreshed(data, refreshes, platform)
        refreshes = {
            k: dataclasses.replace(r, kept_records={name: [keeps(v) for v in r.source[name]]})
            for k, r in refreshes.items()
        }
    after = _refreshed(data, refreshes, platform)
    assert _plain(pivot_slicers.records(after), case) == _plain(rows, case)


def _one(case: str = "two_of_four") -> tuple[bytes, dict[Key, PivotRefresh]]:
    data = _before("pivot_slicers", case)
    return data, _captured(_rows(CAPTURES / "windows" / "pivot_slicers.tsv", case), data)


def _hidden(refresh: PivotRefresh, name: str, change: Callable[[xlio.PivotItem], bool]):
    items = [dataclasses.replace(i, hidden=change(i)) for i in refresh.items[name]]
    return dataclasses.replace(refresh, items={**refresh.items, name: items})


def test_a_refresh_against_its_slicer_is_refused():
    data, refreshes = _one()
    key = ("Pivot", "PT")
    shown = _hidden(refreshes[key], "Region", lambda _: False)
    with pytest.raises(ValueError, match="against its slicer's choice"):
        _refreshed(data, {key: shown}, "windows")


def test_a_page_item_gone_needs_the_one_shown():
    data = _before("pivot_slicer_states", "page_chosen_gone")
    rows = _rows(CAPTURES / "windows" / "pivot_slicer_states.tsv", "page_chosen_gone")
    key = ("Pivot", "PT")
    refresh = _captured(rows, data)[key]
    assert refresh.page_items == {"Product": None}
    for given, match in (({}, "left the source"), ({"Region": 0}, "no page field"),
                         ({"Product": 9}, "page item 9 of field 'Product'")):  # fmt: skip
        with pytest.raises(ValueError, match=match):
            _refreshed(data, {key: dataclasses.replace(refresh, page_items=given)}, "windows")


def test_a_refresh_without_a_slicers_field_is_refused():
    data, refreshes = _one("off_axis")
    key = ("Pivot", "PT")
    refresh = refreshes[key]
    for given, match in (
        ({"items": {"Region": refresh.items["Region"]}}, "no items for field '(Product|Code)'"),
        ({"shared_items": {"Region": refresh.shared_items["Region"]}}, "no shared items"),
    ):
        with pytest.raises(ValueError, match=match):
            _refreshed(data, {key: dataclasses.replace(refresh, **given)}, "windows")
