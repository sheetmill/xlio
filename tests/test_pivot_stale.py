"""Pivot caches whose source changed since: what is reported, and Excel's mark in the cache."""

from __future__ import annotations

import io
import re
import zipfile

import pytest
from capture import pivot_join as suite

import xlio
import xlio.edit
from tests.test_pivot_join import AXES, VALUES, _twice
from xlio._pivot_write import marked_clean, with_clean_mark
from xlio.edit import StaleSource

CACHE = "xl/pivotCache/pivotCacheDefinition1.xml"
RECORDS = "xl/pivotCache/pivotCacheRecords1.xml"
ON = (("Pivot", "PT"),)


def _replaced(data: bytes, part: str, change) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as old, zipfile.ZipFile(out, "w") as new:
        for info in old.infolist():
            held = old.read(info)
            new.writestr(info, change(held) if info.filename == part else held)
    return out.getvalue()


def _marked() -> bytes:
    return _replaced(_twice()[0], CACHE, lambda c: with_clean_mark(c, True))


def _edited(data: bytes, change) -> tuple[dict[str, StaleSource], bytes]:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        change(package)
        found = package.book.stale_pivot_caches()
        package.save_to(out)
    with zipfile.ZipFile(out) as z:
        return found, z.read(CACHE)


def _amount(value):
    """The first record's last field."""
    box = suite._RANGE.split(":")[1]
    column = ord(re.sub(r"\d", "", box)) - 64
    return lambda p: p.sheet("Data").set(2, column, value), column


def test_a_source_as_the_records_is_not_listed():
    found, cache = _edited(_marked(), lambda p: None)
    assert found == {}
    assert marked_clean(cache)
    off_source = lambda p: p.sheet("Data").set(2, 30, 5.0)  # noqa: E731
    found, cache = _edited(_marked(), off_source)
    assert found == {}
    assert marked_clean(cache)


def test_a_cell_that_differs():
    change, column = _amount(7777.0)
    found, cache = _edited(_marked(), change)
    assert found == {CACHE: StaleSource(ON, (("Data", 2, column),))}
    assert not marked_clean(cache)
    assert b"{F4336242" not in cache  # the whole extension, as Excel leaves it out


def test_a_stale_cache_keeps_its_mark_where_the_edit_leaves_its_source():
    """As in Excel: typing beside the source changes nothing; into it, the mark goes."""
    change, column = _amount(7777.0)
    stale = _replaced(_edited_file(_marked(), change), CACHE, lambda c: with_clean_mark(c, True))
    found, cache = _edited(stale, lambda p: p.sheet("Data").set(2, 30, 5.0))
    assert found == {CACHE: StaleSource(ON, (("Data", 2, column),))}
    assert marked_clean(cache)
    found, cache = _edited(stale, _amount(8888.0)[0])
    assert found == {CACHE: StaleSource(ON, (("Data", 2, column),))}
    assert not marked_clean(cache)


def _edited_file(data: bytes, change) -> bytes:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        change(package)
        package.save_to(out)
    return out.getvalue()


def test_a_cell_written_again_with_its_value():
    with xlio.open(io.BytesIO(_marked())) as book:
        held = {(c.row, c.column): c.value for c in book["Data"].cells()}
    _, column = _amount(None)
    found, cache = _edited(_marked(), lambda p: p.sheet("Data").set(2, column, held[2, column]))
    assert found == {}
    assert marked_clean(cache)


def test_a_source_of_another_size():
    """A header renamed, or a range of another height: no list of cells."""
    found, cache = _edited(_marked(), lambda p: p.sheet("Data").set(1, 1, "Else"))
    assert found == {CACHE: StaleSource(ON, (), True)}
    assert not marked_clean(cache)
    last = int(re.sub(r"\D", "", suite._RANGE.split(":")[1]))
    narrower = suite._RANGE.replace(str(last), str(last - 1)).encode()
    data = _replaced(_marked(), CACHE, lambda c: c.replace(suite._RANGE.encode(), narrower))
    assert _edited(data, lambda p: None)[0] == {CACHE: StaleSource(ON, (), True)}


@pytest.mark.parametrize(
    ("part", "old", "new", "reason"),
    [
        (RECORDS, rb"<r>.*</r>", b"", "no_records"),
        (CACHE, rb' sheet="Data"', b' sheet="Gone"', "source_gone"),
        (CACHE, rb'<worksheetSource [^>]*>', b'<worksheetSource name="Gone"/>', "source_gone"),
        (CACHE, rb'<worksheetSource ', b'<worksheetSource r:id="rId9" ', "source_outside"),
        (CACHE, rb'<cacheSource type="worksheet">.*</cacheSource>',
         b'<cacheSource type="external" connectionId="1"/>', "source_outside"),
    ],
)  # fmt: skip
def test_a_source_that_cannot_be_compared_says_why(part, old, new, reason):
    data = _replaced(_marked(), part, lambda c: re.sub(old, new, c, count=1, flags=re.S))
    with xlio.edit.open(io.BytesIO(data)) as package:
        found = package.book.stale_pivot_caches()
    assert found == {CACHE: StaleSource(ON, not_compared=reason)}


def test_a_refresh_puts_the_mark_back():
    """One without the mark, refreshed over a source as it is, and over one this edit changed."""
    data, refresh, _ = _twice()
    bare = _replaced(data, CACHE, lambda c: with_clean_mark(c, False))
    refreshed = lambda p: p.sheet("Pivot").refresh_pivot("PT", refresh)  # noqa: E731
    found, cache = _edited(bare, refreshed)
    assert found == {}
    assert marked_clean(cache)

    def both(package):
        refreshed(package)
        _amount(7777.0)[0](package)

    found, cache = _edited(bare, both)
    assert [len(s.cells) for s in found.values()] == [1]
    assert not marked_clean(cache)


def test_a_new_table_joins_a_cache_older_than_its_source():
    """Over the records, whatever the cells hold: both tables are then on the stale cache."""
    data, refresh, _ = _twice()

    def add(package):
        _amount(7777.0)[0](package)
        package.sheet("Pivot").add_pivot_table(
            f"Data!{suite._RANGE}", refresh, share_cache_with=("Pivot", "PT"), row=40, column=1,
            values=VALUES, name="Second", **AXES,
        )  # fmt: skip

    (stale,) = _edited(data, add)[0].values()
    assert stale.tables == (("Pivot", "PT"), ("Pivot", "Second"))
    assert len(stale.cells) == 1


def test_dates_numbers_and_long_texts_compared():
    from datetime import datetime

    from xlio._pivot_stale import _headed, _same

    assert _same(45000.5, datetime(2023, 3, 15, 12), False)
    assert _same(45000.500001, datetime(2023, 3, 15, 12), False)  # a record has whole seconds
    assert not _same(45001.0, datetime(2023, 3, 15), False)
    assert _same(0.1 + 0.2, 0.3, False)
    assert not _same(1.0, True, False)
    assert _same("EAST", "East", False)
    assert _same("x" * 300, "x" * 255, False)
    assert not _same(None, "", False)
    assert _headed("Units", False, "Units2", {"units"})
    assert not _headed("Units", False, "Units2", set())
    assert _headed(2024.0, False, "2024", set())
    assert not _headed(2024.0, False, "2023", set())
