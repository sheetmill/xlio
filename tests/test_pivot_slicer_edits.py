"""Slicers' items and timelines' dates chosen, as Excel chooses them (capture ``pivot_slicers``)."""

from __future__ import annotations

import datetime
import io
import re

import pytest
from capture import pivot_slicers

import xlio
import xlio.edit
from tests.test_pivot_refresh import _refresh_of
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
