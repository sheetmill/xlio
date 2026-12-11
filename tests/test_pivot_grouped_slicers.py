"""Slicers and timelines on grouped fields (capture ``pivot_grouped_slicers``)."""

from __future__ import annotations

import io
import re

import pytest
from capture import pivot_grouped_slicers as suite

import xlio
import xlio.edit
from tests.test_pivot_refresh import CAPTURES, _rows
from tests.test_pivot_regroup import _regrouped
from tests.test_pivot_slicers import _captured, _plain, _refreshed

STEPS = [(case, n) for case, (_, steps) in suite.CASES.items() for n in range(1, len(steps) + 1)]
OPS = {(c, n): s if isinstance(s := suite.CASES[c][1][n - 1], str) else s["op"] for c, n in STEPS}
REFRESHES = [at for at in STEPS if OPS[at] == suite._REFRESH]
BOX = xlio.edit.DrawingBox(
    xlio.Anchor("twoCell", xlio.Marker(5, 0, 1, 0), xlio.Marker(8, 0, 14, 0), edit_as="oneCell"),
    0, 0, 1828800, 2524125,
)  # fmt: skip


def _given(case: str, n: int, platform: str = "windows") -> list:
    if platform == "mac":
        return _rows(CAPTURES / f"{suite.SUITE}.tsv", case)
    rows = _rows(CAPTURES / "windows" / f"{suite.SUITE}.tsv", case)
    return [[r[0].removeprefix(f"{n}:"), *r[1:]] for r in rows if r[0].startswith(f"{n}:")]


def _base(case: str, n: int) -> bytes:
    """The copy step ``n`` starts from."""
    return (suite.FILES / f"{case}.{n - 1}.xlsx").read_bytes()


def _alike(rows: list) -> list[str]:
    """The rows of a refresh compared; Excel for Mac leaves ``>`` in an attribute as it is."""
    return sorted(r.replace("&gt;", ">") for r in _plain(rows, ""))


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(("case", "n"), REFRESHES)
def test_refreshed(case, n, platform):
    rows, data = _given(case, n, platform), _base(case, n)
    out = _refreshed(data, _captured(rows, data), platform)
    assert _alike(suite.slicers.records(out)) == _alike(rows)


_LEFT = re.compile(r'\s(?:pivotCacheId|scrollPosition|mc:Ignorable|xmlns:\w+)="[^"]*"')


def _edited(rows: list) -> list[str]:
    """The rows of an edit: without the records, ids, and what Excel's own views add."""
    out = []
    for row in _plain(rows, ""):
        if "pivotCacheRecords" not in row:
            row = _LEFT.sub("", row)
            out.append(row.replace(" >", ">"))
    return sorted(set(out))


def _driven(data: bytes) -> set[str]:
    with xlio.open(io.BytesIO(data)) as book:
        return {c.source_name for c in (*book.slicer_caches, *book.timeline_caches)}


# a field no table places, whose items the recording before its slicer does not give
ADDED = [at for at in STEPS if OPS[at] == "slicer" and at != ("periods_off", 1)]


@pytest.mark.parametrize(("case", "n"), [a for a in STEPS if OPS[a] == "slicer_select"])
def test_chosen(case, n):
    rows, data, step = _given(case, n), _base(case, n), suite.CASES[case][1][n - 1]
    refreshes = _captured(rows, data)
    with xlio.open(io.BytesIO(data)) as book:
        (cache,) = [c for c in book.slicer_caches if c.name == step["cache"]]
    items = [float(i) if i.isdigit() and cache.source_name == "Code" else i
             for i in step["selected"]]  # fmt: skip
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        mine = {k: v for k, v in refreshes.items() if k in cache.tables}
        package.book.set_slicer_items(cache.name, items, mine)
        package.save_to(out)
    assert _edited(suite.slicers.records(out.getvalue())) == _edited(rows)


@pytest.mark.parametrize(("case", "n"), ADDED)
def test_added(case, n):
    rows, data, step = _given(case, n), _base(case, n), suite.CASES[case][1][n - 1]
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        refreshes = _captured(rows, data)
        package.sheet("Pivot").add_slicer(step["field"], [("Pivot", "PT")], refreshes, box=BOX)
        package.save_to(out)
    assert _edited(suite.slicers.records(out.getvalue())) == _edited(rows)


# two tables, each on a cache of its own, in the other
GROUPED = [at for at in STEPS if OPS[at] == "press_keys" and at[0] != "group_dates_chosen"]


@pytest.mark.parametrize(("case", "n"), GROUPED)
def test_grouped_and_ungrouped(case, n):
    """The slicers of the fields that go leave; one on numbers grouped in place chooses all."""
    rows, data = _given(case, n), _base(case, n)
    left = {m for r in rows if r[0] == "part"
            for m in re.findall(r'CacheDefinition .*?sourceName="([^"]*)"', r[2])}  # fmt: skip
    out = _regrouped(data, rows, "PT", _driven(data) & left)
    assert _edited(suite.slicers.records(out)) == _edited(rows)
    with xlio.open(io.BytesIO(out)) as book:
        names = {c.name for c in (*book.slicer_caches, *book.timeline_caches)}
        views = (*book["Pivot"].slicers, *book["Pivot"].timelines)
        assert {v.cache for v in views} == names
        assert {d.name for d in book.defined_names} == names
