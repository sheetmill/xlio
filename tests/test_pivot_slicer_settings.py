"""Slicers' and timelines' settings, at a refresh and set (capture ``pivot_slicer_settings``)."""

from __future__ import annotations

import dataclasses
import io
import re

import pytest
from capture import pivot_slicer_settings as suite

import xlio
import xlio.edit
from tests.test_pivot_refresh import CAPTURES, _refresh_of, _rows
from tests.test_pivot_slicers import _before as before
from tests.test_pivot_slicers import _captured, _plain, _refreshed

KEY = ("Pivot", "PT")


def _alike(rows: list[str]) -> list[str]:
    """A view's attributes in any order, as the bases are written."""
    return [re.sub(r"<timeline [^>]*>", lambda m: " ".join(sorted(m[0][10:-2].split(" "))), r)
            for r in rows]  # fmt: skip


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(suite.CASES))
def test_a_refresh_keeps_the_settings_and_lays_the_items_by_them(case, platform):
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / f"{suite.SUITE}.tsv", case)
    data = suite._base(case)
    if case == "hidden_unmarked":  # hidden but not marked: Excel does not keep the first
        data = _unhidden(data)
    after = suite.records(_refreshed(data, _captured(rows, data), platform))
    base = suite.CASES[case][0]
    assert _alike(_plain(after, base)) == _alike(_plain(rows, base))


def _unhidden(data: bytes) -> bytes:
    import zipfile

    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            dst.writestr(info, src.read(info).replace(suite._HIDE.encode(), b""))
    return out.getvalue()


def _own(data: bytes) -> dict[tuple[str, str], xlio.edit.PivotRefresh]:
    """The table's refresh over the records it has, which an edit needs."""
    with xlio.open(io.BytesIO(data)) as book:
        (table,) = book["Pivot"].pivot_tables
        cells = {(c.row, c.column): c.value for c in book["Pivot"].cells()}
        records = list(table.cache.records())
        driven = {c.source_name for c in book.slicer_caches}
        refresh = _refresh_of(table, records, cells, driven)
    return {KEY: refresh}


def _caches(data: bytes) -> list[xlio.SlicerCache]:
    with xlio.open(io.BytesIO(data)) as book:
        return list(book.slicer_caches)


@pytest.mark.parametrize(
    "change",
    [
        {"sort_order": "descending"},
        {"_custom_lists": False},
        {"cross_filter": "none"},
        {"cross_filter": "showItemsWithNoData"},
        {"show_missing": False},
        {"_hides_no_data": True},
    ],
    ids=lambda c: next(iter(c)) + str(next(iter(c.values()))),
)
def test_a_slicers_settings_set_and_back(change):
    data = before("pivot_slicers", "two_slicers")
    found = _caches(data)
    out = data
    for k in (0, 1):  # set, then back as it was
        wanted = dataclasses.replace(_caches(out)[0], **(
            change if k == 0 else {n: getattr(found[0], n) for n in change}))  # fmt: skip
        made = io.BytesIO()
        with xlio.edit.open(io.BytesIO(out)) as package:
            package.book._set_slicer_cache(wanted, _own(out))
            package.save_to(made)
        out = made.getvalue()
        got = _caches(out)
        assert {n: getattr(got[0], n) for n in change} == {n: getattr(wanted, n) for n in change}
        assert got[1] == found[1]
        chosen = [{i.index for i in c.items if i.selected} for c in (found[0], got[0])]
        assert chosen[0] == chosen[1]
        if change == {"sort_order": "descending"} and k == 0:
            shown = [[i.index for i in c.items if not i.no_data] for c in (found[0], got[0])]
            assert shown[0] == shown[1][::-1]
    assert got == found


def test_a_cache_changed_otherwise_is_refused():
    data = before("pivot_slicers", "two_slicers")
    found = _caches(data)[0]
    with xlio.edit.open(io.BytesIO(data)) as package:
        for change, match in (
            ({"source_name": "Code"}, "more than its settings"),
            ({"_hides_no_data": True, "cross_filter": "none"}, "does not mark"),
        ):
            with pytest.raises(ValueError, match=match):
                package.book._set_slicer_cache(dataclasses.replace(found, **change), _own(data))
        with pytest.raises(KeyError):
            package.book._set_slicer_cache(dataclasses.replace(found, name="None"), _own(data))


def _view(data: bytes, what: str):
    with xlio.open(io.BytesIO(data)) as book:
        return getattr(book["Pivot"], what)[0]


@pytest.mark.parametrize("case", ["view", "timeline_view"])
def test_a_view_set_as_excel_writes_it(case):
    """Every attribute at once, as Excel's copy has it; then its name and its place."""
    base = suite.CASES[case][0]
    data = before("pivot_slicers", base)
    what = "slicers" if case == "view" else "timelines"
    one = what[:-1]
    old = _view(data, what)
    if one == "slicer":
        wanted = dataclasses.replace(old, caption="Where", column_count=2, _show_header=False,
                                     style="SlicerStyleDark3", row_height=30.0)  # fmt: skip
    else:
        wanted = dataclasses.replace(
            old, caption="When", level=1, style="TimeSlicerStyleLight3", _show_header=False,
            _show_selection_label=False, _show_time_level=False, _show_scrollbar=False,
        )  # fmt: skip
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        package.sheet("Pivot")._set_view(one, old.name.upper(), wanted, None)
        package.save_to(out)
    assert _view(out.getvalue(), what) == wanted
    rows = _rows(CAPTURES / "windows" / f"{suite.SUITE}.tsv", case)
    excel = next(re.search(rf"<{one} .*?/>", r[2])[0] for r in rows
                 if r[0] == "part" and f"xl/{what}/" in r[1])  # fmt: skip
    with xlio.open(out) as book:
        part = next(n for n in book.parts if n.startswith(f"xl/{what}/{one}"))
        ours = re.search(rf"<{one} .*?/>", book.parts.read(part).decode())[0]
    # Excel's refresh scrolls the timeline to other dates
    plain = [re.sub(r' (xr10:uid|scrollPosition)="[^"]*"', "", x) for x in (ours, excel)]
    assert plain[0] == plain[1]


def test_a_slicer_renamed_and_moved():
    data = before("pivot_slicers", "two_slicers")
    with xlio.open(io.BytesIO(data)) as book:
        first, second = book["Pivot"].slicers
        marker = xlio.Marker
        anchor = xlio.Anchor("twoCell", marker(9, 0, 2, 0), marker(12, 0, 9, 0),
                             edit_as="oneCell")  # fmt: skip
    box = xlio.edit.DrawingBox(anchor, 5_000_000, 400_000, 1_800_000, 1_300_000)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        sheet = package.sheet("Pivot")
        renamed = dataclasses.replace(first, name="Where & how")
        sheet._set_view("slicer", first.name, renamed, box)
        for change, match in (({"name": "where & HOW"}, "already"), ({"cache": "x"}, "cache"),
                              ({"column_count": 0}, "one column")):  # fmt: skip
            with pytest.raises(ValueError, match=match):
                sheet._set_view("slicer", second.name, dataclasses.replace(second, **change), None)
        with pytest.raises(ValueError, match="changed already"):
            sheet._set_view("slicer", first.name, first, None)
        with pytest.raises(KeyError):
            sheet._set_view("slicer", "No such", first, None)
        package.save_to(out)
    with xlio.open(out) as book:
        assert book["Pivot"].slicers == (renamed, second)
        (drawing,) = [n for n in book.parts if re.fullmatch(r"xl/drawings/drawing\d+\.xml", n)]
        text = book.parts.read(drawing).decode()
    assert text.count('name="Where &amp; how"') == 2  # the shape's and the slicer's
    assert f'name="{first.name}"' not in text
    assert '<a:off x="5000000" y="400000"/><a:ext cx="1800000" cy="1300000"/>' in text
    assert text.count("<xdr:twoCellAnchor") == 2
