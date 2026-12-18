"""A pivot chart whose table goes stays as a plain chart (capture ``pivot_chart_unlink``, both
platforms), and a cache goes with the last table, slicer or timeline that reads it."""

from __future__ import annotations

import io
import re
import zipfile

import pytest
from capture import pivot_chart_unlink
from capture.clear_ops import _one_line

import xlio
import xlio.edit
from tests.test_pivot_refresh import CAPTURES, _rows

FILES = pivot_chart_unlink.FILES / "pivot_chart_unlink"  # Excel's saves of the bases, unchanged
_UNIQUE = re.compile(r'(<c16:uniqueId val=")[^"]*(")')


def _removed(data: bytes, *steps: tuple[str, str, str]) -> bytes:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        for sheet, what, name in steps:
            getattr(package.sheet(sheet), f"remove_{what}")(name)
        package.save_to(out)
    return out.getvalue()


def _parts(data: bytes) -> dict[str, bytes]:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return {n: z.read(n) for n in z.namelist()}


def _charts(folder: str, case: str) -> dict[str, str]:
    """Each chart part Excel saved in the case, its series' ids aside."""
    path = CAPTURES / folder / "pivot_chart_unlink.tsv"
    return {r[1]: _UNIQUE.sub(r"\1\2", r[2]) for r in _rows(path, case) if r[0] == "chart"}


def _ours(data: bytes) -> dict[str, str]:
    return {n: _UNIQUE.sub(r"\1\2", _one_line(d.decode())) for n, d in _parts(data).items()
            if re.fullmatch(r"xl/charts/chart\d+\.xml", n)}  # fmt: skip


def _bare(data: bytes) -> bytes:
    """A workbook with its charts' caches taken out: what a file Excel never saved may hold."""
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        with xlio.open(io.BytesIO(data)) as book:
            charts = [c for s in book.sheets for c in s.charts]
        for chart in charts:
            for series in chart.series:
                for held in (series.tx, series.cat, series.val):
                    package.chart(chart.part).set_cache(held.where, None)
        package.save_to(out)
    return out.getvalue()


def _data(xml: str) -> list[str]:
    return re.findall(r"<c:(?:tx|cat|val)>.*?</c:(?:tx|cat|val)>", xml)


# the charts whose file holds caches: named literals wherever the workbook opened but for the
# Mac's chart on the table's own sheet, which it numbers (not followed)
@pytest.mark.parametrize(
    ("folder", "part"), [("windows", "xl/charts/chart1.xml"), ("windows", "xl/charts/chart2.xml"),
                         ("", "xl/charts/chart2.xml")],
)  # fmt: skip
@pytest.mark.parametrize("base", ["saved", "nested", "formats"])
def test_a_pivot_chart_with_caches_is_written_as_excel_writes_it(folder, part, base):
    """Excel's chart after the table went, from the one it saved of the same base unchanged."""
    from xlio.edit import _unlinked

    stored = _charts(folder, f"{'cached' if base == 'saved' else base}_none")[part]
    ours = _unlinked(stored.replace("\\r\\n", "\r\n").encode(), part)
    assert _one_line(ours.decode()) == _charts(folder, f"{base}_clear")[part]


@pytest.mark.parametrize("case", ["saved_clear", "saved_clear_pivot"])
def test_a_table_removed_leaves_the_charts_excel_leaves(case):
    data = pivot_chart_unlink.base("saved", "b.xlsx", "Pivot" if "pivot" in case else "Data")
    ours = _ours(_removed(data, ("Pivot", "pivot_table", "PT")))
    assert ours == _charts("windows", case)


def test_the_mac_numbers_a_chart_on_the_tables_own_sheet_as_not_written_here():
    for case, opened in (("cached_clear", "Data"), ("cached_clear_pivot", "Pivot")):
        assert "<c:v>Series3</c:v>" in _charts("", case)["xl/charts/chart1.xml"], opened
    assert "<c:v>Cherry</c:v>" in _charts("", "cached_clear_next")["xl/charts/chart1.xml"]


# where Excel kept the references of a chart without caches: every chart on Windows when the
# workbook opens on a sheet without one; on the Mac, the chart on the other sheet
@pytest.mark.parametrize(
    ("folder", "part"), [("windows", "xl/charts/chart1.xml"), ("windows", "xl/charts/chart2.xml"),
                         ("", "xl/charts/chart2.xml")],
)  # fmt: skip
@pytest.mark.parametrize("base", ["basic", "nest"])
def test_a_pivot_chart_without_caches_keeps_its_references_as_excel_does(folder, part, base):
    data = _bare((FILES / f"{base}.xlsx").read_bytes())
    ours = _ours(_removed(data, ("Pivot", "pivot_table", "PT")))
    assert _data(ours[part]) == _data(_charts(folder, f"{base}_clear")[part])


def test_labels_join_the_levels_and_a_huge_count_costs_nothing():
    from xlio.edit import _label_points, _literal

    point = xlio.CachePoint
    levels = ((point(0, "a"), point(1, "b"), point(3, "c")), (point(0, "X"), point(2, "Y")))
    labels = _label_points(xlio.MultiLevelStrCache(4, levels))
    assert [(p.idx, p.text) for p in labels] == [(0, "X a"), (1, "X b"), (3, "Y c")]
    crafted = _literal(xlio.NumCache("General", 2_000_000_000, (point(5, "1"),)), blanks=True)
    assert [p.idx for p in crafted.cache.points] == [5]


def test_the_charts_excel_saved_unchanged_are_this_tests_inputs():
    """The fixtures are Excel for Windows' saves of the bases, their charts as the capture has
    them."""
    for base in ("basic", "nest"):
        saved = _ours((FILES / f"{base}.xlsx").read_bytes())
        excel = _charts("windows", f"{base}_none")
        assert saved == excel


@pytest.mark.parametrize("folder", ["windows", ""])
def test_excel_writes_the_same_charts_whether_the_table_is_cleared_or_its_rows_deleted(folder):
    assert _charts(folder, "basic_rows") == _charts(folder, "basic_clear")


def test_the_other_form_depends_on_the_sheet_the_workbook_opened_on():
    """Excel holds the points as literals in some charts (not written here): on Windows, the
    chart on the sheet not shown when the workbook opened on the other's."""
    literal = {
        (folder, case, n)
        for folder in ("windows", "")
        for case in ("basic_clear", "basic_clear_pivot", "basic_clear_next")
        for n, xml in _charts(folder, case).items()
        if "<c:numLit>" in xml
    }
    assert literal == {
        ("windows", "basic_clear_pivot", "xl/charts/chart2.xml"),
        ("windows", "basic_clear_next", "xl/charts/chart1.xml"),
        ("", "basic_clear", "xl/charts/chart1.xml"),
        ("", "basic_clear_pivot", "xl/charts/chart1.xml"),
        ("", "basic_clear_pivot", "xl/charts/chart2.xml"),
        ("", "basic_clear_next", "xl/charts/chart1.xml"),
    }


@pytest.mark.parametrize("base", ["basic", "nest"])
def test_the_charts_read_back_as_plain_charts_and_the_table_and_its_cache_go(base):
    data = _removed((FILES / f"{base}.xlsx").read_bytes(), ("Pivot", "pivot_table", "PT"))
    names = set(_parts(data))
    assert not {n for n in names if re.search(r"pivot(Tables|Cache)/", n)}
    assert {"xl/charts/chart1.xml", "xl/charts/chart2.xml"} <= names
    with xlio.open(io.BytesIO(data)) as book:
        charts = [c for s in book.sheets for c in s.charts]
        assert len(charts) == 2
        for chart in charts:
            assert chart.pivot_source is None
            for series in chart.series:
                tx, cat, val = series.tx, series.cat, series.val
                assert (tx and tx.type, bool(tx and tx.text)) == ("v", True)
                assert (cat and cat.type, val and val.type) == ("strLit", "numLit")


def test_every_other_byte_of_the_chart_is_kept():
    data = (FILES / "basic.xlsx").read_bytes()
    before = _parts(data)["xl/charts/chart1.xml"]
    after = _parts(_removed(data, ("Pivot", "pivot_table", "PT")))["xl/charts/chart1.xml"]
    strip = re.compile(rb"<c:pivotSource>.*?</c:pivotSource>|<c:(tx|cat|val)>.*?</c:\1>")
    assert strip.sub(b"", before) == strip.sub(b"", after)


@pytest.mark.parametrize(
    ("base", "views", "order"),
    [("pivot_slicers/one.before", [("slicer", "Region")], "table first"),
     ("pivot_slicers/one.before", [("slicer", "Region")], "views first"),
     ("pivot_slicers/timeline.before", [("slicer", "Region"), ("timeline", "Date")],
      "table first")],
)  # fmt: skip
def test_a_cache_goes_with_the_last_table_and_view_that_read_it(base, views, order):
    """As when a sheet's deletion takes its table and the slicers and timelines on it. A
    timeline removed before its table asks for the table's refresh (its field is on no axis)."""
    data = (pivot_chart_unlink.FILES / f"{base}.xlsx").read_bytes()
    table = [("Pivot", "pivot_table", "PT")]
    shown = [("Pivot", kind, name) for kind, name in views]
    parts = _parts(_removed(data, *(table + shown if order == "table first" else shown + table)))
    assert not {n for n in parts if re.search(r"(pivot\w+|slicer\w*|timeline\w*)/", n)}
    book = parts["xl/workbook.xml"]
    for gone in (rb"<pivotCaches?\b", rb"slicerCaches?\b", rb"timelineCaches?\b", rb"Slicer_"):
        assert not re.search(gone, book)
    with xlio.open(io.BytesIO(_removed(data, *table, *shown))) as read:
        assert not [t for s in read.sheets for t in s.pivot_tables]


def test_a_cache_stays_while_a_view_still_reads_it():
    data = (pivot_chart_unlink.FILES / "pivot_slicers/timeline.before.xlsx").read_bytes()
    parts = _parts(_removed(data, ("Pivot", "pivot_table", "PT"), ("Pivot", "slicer", "Region")))
    assert "xl/pivotCache/pivotCacheDefinition1.xml" in parts
    assert re.search(rb"<pivotCache\b", parts["xl/workbook.xml"])


def test_a_timeline_removed_before_its_table_is_refused_without_the_refresh():
    """Both orders give one result or a refusal: the table first, then its views, takes them all;
    the timeline first asks for the refresh of a table about to go, and says which order works."""
    data = (pivot_chart_unlink.FILES / "pivot_slicers/timeline.before.xlsx").read_bytes()
    with xlio.edit.open(io.BytesIO(data)) as package:
        sheet = package.sheet("Pivot")
        with pytest.raises(ValueError, match="remove it first, then the timeline"):
            sheet.remove_timeline("Date")
        sheet.remove_pivot_table("PT")  # nothing was changed by the refusal
        sheet.remove_timeline("Date")
        sheet.remove_slicer("Region")
        out = io.BytesIO()
        package.save_to(out)
    table_first = _removed(data, ("Pivot", "pivot_table", "PT"), ("Pivot", "timeline", "Date"),
                           ("Pivot", "slicer", "Region"))  # fmt: skip
    assert _parts(out.getvalue()) == _parts(table_first)
