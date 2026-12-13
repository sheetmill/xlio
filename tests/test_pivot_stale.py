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


def _edited(
    data: bytes, change, listed: list | None = None
) -> tuple[dict[str, StaleSource], bytes]:
    """What is reported after ``change``, and the cache as saved; its cells go into ``listed``."""
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        change(package)
        found = package.book.stale_pivot_caches()
        for s in found.values() if listed is not None else ():
            listed += s.cells()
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
    cells: list = []
    found, cache = _edited(_marked(), change, cells)
    assert found == {CACHE: StaleSource(ON)}
    assert cells == [("Data", 2, column)]
    assert not marked_clean(cache)
    assert b"{F4336242" not in cache  # the whole extension, as Excel leaves it out


def test_a_stale_cache_keeps_its_mark_where_the_edit_leaves_its_source():
    """As in Excel: typing beside the source changes nothing; into it, the mark goes."""
    change, _ = _amount(7777.0)
    stale = _replaced(_edited_file(_marked(), change), CACHE, lambda c: with_clean_mark(c, True))
    found, cache = _edited(stale, lambda p: p.sheet("Data").set(2, 30, 5.0))
    assert found == {CACHE: StaleSource(ON)}
    assert marked_clean(cache)
    found, cache = _edited(stale, _amount(8888.0)[0])
    assert found == {CACHE: StaleSource(ON)}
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
    assert found == {CACHE: StaleSource(ON, resized=True)}
    assert not marked_clean(cache)
    last = int(re.sub(r"\D", "", suite._RANGE.split(":")[1]))
    narrower = suite._RANGE.replace(str(last), str(last - 1)).encode()
    data = _replaced(_marked(), CACHE, lambda c: c.replace(suite._RANGE.encode(), narrower))
    assert _edited(data, lambda p: None)[0] == {CACHE: StaleSource(ON, resized=True)}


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

    cells: list = []
    _, cache = _edited(bare, both, cells)
    assert len(cells) == 1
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

    cells: list = []
    (stale,) = _edited(data, add, cells)[0].values()
    assert stale.tables == (("Pivot", "PT"), ("Pivot", "Second"))
    assert len(cells) == 1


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


def test_the_cells_are_read_as_the_caller_goes():
    """Over the workbook as it is when the first is asked for, edits since the report included."""
    change, column = _amount(7777.0)
    with xlio.open(io.BytesIO(_marked())) as book:
        held = {(c.row, c.column): c.value for c in book["Data"].cells()}
    with xlio.edit.open(io.BytesIO(_marked())) as package:
        sheet = package.sheet("Data")
        change(package)
        sheet.set(4, column, 8888.0)
        (found,) = package.book.stale_pivot_caches().values()
        going = found.cells()
        assert next(going) == ("Data", 2, column)
        sheet.set(4, column, held[4, column])
        assert list(going) == [("Data", 4, column)]  # read already
        assert list(found.cells()) == [("Data", 2, column)]
        sheet.set(1, 1, "Else")
        assert list(found.cells()) == []
        assert list(StaleSource(ON, resized=True).cells()) == []
    with pytest.raises(ValueError, match="the package is closed"):
        next(found.cells())


@pytest.mark.parametrize("ends", ["below", "name"])
def test_a_range_that_ends_below_its_data(ends):
    """Its records go down to the last used cell of its columns, and a blank one more."""
    last = int(re.sub(r"\D", "", suite._RANGE.split(":")[1]))
    _, width = _amount(None)
    to = chr(64 + width)

    def whole(cache: bytes) -> bytes:
        if ends == "below":
            return cache.replace(suite._RANGE.encode(), f"A1:{to}1048576".encode())
        return re.sub(rb"<worksheetSource [^>]*>", b'<worksheetSource name="Both"/>', cache)

    blank = b"<r>" + b"<m/>" * width + b"</r></pivotCacheRecords>"
    data = _replaced(_marked(), CACHE, whole)
    data = _replaced(data, RECORDS, lambda r: r.replace(b"</pivotCacheRecords>", blank))

    def found(change):
        def both(package):
            package.book.set_name("Both", f"Data!$A:${to}")
            change(package)

        cells: list = []
        sources = _edited(data, both, cells)[0]
        return [s.resized for s in sources.values()], cells

    assert found(lambda p: None) == ([], [])
    assert found(lambda p: p.sheet("Data").set(last + 9, width + 3, 1.0)) == ([], [])
    assert found(_amount(7777.0)[0]) == ([False], [("Data", 2, width)])
    for rows in (1, 2):
        assert found(lambda p, n=rows: p.sheet("Data").set(last + n, width, 1.0)) == ([True], [])

    def emptied(package, style=None):
        for column in range(1, width + 1):
            package.sheet("Data").set(last, column, None, style=style)

    def bold(package):
        style = package.styles.cell_format(0, xlio.edit.Change(bold=True))
        package.sheet("Data").set_style(last + 9, 1, style)

    assert found(lambda p: emptied(p, 0)) == ([True], [])
    resized, cells = found(lambda p: (bold(p), emptied(p, 0)))  # ten blank records more
    assert (resized, cells) == ([True], [])
    resized, cells = found(emptied)  # its cells keep their formats, and are used as before
    assert resized == [False]
    assert {row for _, row, _ in cells} == {last}
    assert found(bold) == ([], [])  # blank records more, and nothing else


@pytest.mark.parametrize("sheet", ["Pivot", None])
def test_an_edit_off_the_source_s_sheet_keeps_the_mark(sheet):
    """Another sheet's cell, or the workbook changed (a sheet added): the cache is clean still,
    and a later edit of its source takes the mark off as before."""

    def change(p: xlio.edit.Package) -> None:
        if sheet is None:
            p.book.create_sheet("Added")
        else:
            p.sheet(sheet).set(40, 20, 5.0)

    _, cache = _edited(_marked(), change)
    assert marked_clean(cache)
    edit, _ = _amount(-1.0)
    _, cache = _edited(_marked(), lambda p: (change(p), edit(p)))
    assert not marked_clean(cache)
