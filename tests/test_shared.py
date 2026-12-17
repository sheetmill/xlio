"""Readings of parts kept across workbooks: given only where nothing can tell them apart."""

from __future__ import annotations

import dataclasses
import io
import xml.etree.ElementTree as ET
from pathlib import Path

import pytest

import xlio
from xlio import _shared

PIVOT = Path(__file__).parent / "files" / "pivot_refresh" / "basic.after.xlsx"


@pytest.fixture(autouse=True)
def _fresh_store():
    _shared.clear()
    yield
    _shared.clear()


def _tables(data: bytes, limits: xlio.ReadLimits | None = None) -> tuple[xlio.PivotTable, ...]:
    with xlio.open(io.BytesIO(data), limits=limits) as book:
        return book["Pivot"].pivot_tables


def test_a_reading_is_kept_once_its_part_is_met_again():
    data = PIVOT.read_bytes()
    first = _tables(data)
    assert not _shared._kept  # met once: nothing kept
    second = _tables(data)
    assert _shared._kept
    third = _tables(data)
    assert _shared._canonical(first) == _shared._canonical(second) == _shared._canonical(third)


def test_each_reading_has_its_own_elements():
    data = PIVOT.read_bytes()
    _tables(data)
    _tables(data)
    one, two = _tables(data), _tables(data)
    assert one[0].unparsed
    element = one[0].unparsed[0].element
    element.set("changed", "1")
    assert two[0].unparsed[0].element.get("changed") is None
    assert _tables(data)[0].unparsed[0].element.get("changed") is None


def test_each_workbook_gets_its_own_cache_records():
    data = PIVOT.read_bytes()
    for _ in range(3):
        with xlio.open(io.BytesIO(data)) as book:
            table = book["Pivot"].pivot_tables[0]
            assert table.cache is book._pivot_cache(table.cache.part)
            assert list(table.cache.records())


def test_other_limits_are_another_key():
    data = PIVOT.read_bytes()
    _tables(data)
    _tables(data)
    kept = len(_shared._kept)
    _tables(data, xlio.ReadLimits(max_cells=10**6))
    _tables(data, xlio.ReadLimits(max_cells=10**6))
    assert len(_shared._kept) > kept


def test_a_part_given_from_the_store_counts_toward_the_limits():
    data = PIVOT.read_bytes()
    _tables(data)
    _tables(data)
    with xlio.open(io.BytesIO(data)) as kept_book:
        kept_book["Pivot"].pivot_tables  # noqa: B018
        kept_total = kept_book._book.package._total
    _shared.clear()
    with xlio.open(io.BytesIO(data)) as read_book:
        read_book["Pivot"].pivot_tables  # noqa: B018
        assert read_book._book.package._total == kept_total


@dataclasses.dataclass(frozen=True)
class _Frozen:
    a: object


@dataclasses.dataclass
class _Open:
    a: int


@dataclasses.dataclass(frozen=True)
class _Pair:
    a: object
    b: object


@pytest.mark.parametrize(
    ("value", "paths"),
    [
        ((1, "a", None, 2.5, (True,)), []),
        (_Frozen((1, frozenset({"x"}))), []),
        (_Frozen((1, ET.Element("x"))), [("a", 1)]),
        (_Frozen(frozenset({_Frozen(ET.Element("x"))})), None),
        (_Frozen([1]), None),
        (_Frozen({"a": 1}), None),
        (_Open(1), None),
        ((lambda: 1,), None),
    ],
)
def test_only_what_cannot_change_is_kept_and_elements_are_found(value, paths):
    assert _shared.elements(value) == paths


def test_a_field_a_workbook_replaces_is_left_out_of_the_check():
    assert _shared.elements(_Frozen([1]), frozenset({"a"})) == []
    assert _shared.elements(_Pair([1], _Frozen([1])), frozenset({"a"})) is None  # the top only


def test_elements_are_copied_and_their_holders_rebuilt():
    value = _Pair((1, ET.Element("x")), "kept")
    thawed = _shared._thawed(value, tuple(_shared.elements(value) or ()))
    assert thawed.b == "kept"
    assert thawed.a[1] is not value.a[1]
    assert ET.tostring(thawed.a[1]) == ET.tostring(value.a[1])


def test_the_store_is_bounded(monkeypatch):
    monkeypatch.setattr(_shared, "_ENTRIES", 3)
    for k in range(10):
        _shared.offer(k, k, 1)
        _shared.offer(k, k, 1)
    assert list(_shared._kept) == [7, 8, 9]
    monkeypatch.setattr(_shared, "_WEIGHT", 5)
    _shared.offer("big", 1, 6)
    _shared.offer("big", 1, 6)
    assert "big" not in _shared._kept


def test_the_check_finds_a_reading_that_differs(monkeypatch):
    data = PIVOT.read_bytes()
    _tables(data)
    _tables(data)
    key = next(k for k in _shared._kept if k[0] == "pivotTable")
    table, weight, paths = _shared._kept[key]
    _shared._kept[key] = (dataclasses.replace(table, name="other"), weight, paths)
    monkeypatch.setattr(_shared, "CHECK", True)
    with pytest.raises(AssertionError, match="a reading kept differs"):
        _tables(data)
