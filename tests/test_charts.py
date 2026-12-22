"""Charts read into a model, and written back with every byte kept but those an edit names."""

from __future__ import annotations

import dataclasses
import io
import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import pytest

import xlio
import xlio.edit
from xlio import _charts
from xlio._charts import CachePoint, MultiLevelStrCache, NumCache, StrCache

DRAWINGS = Path(__file__).parent / "files" / "excel" / "drawings.xlsx"
C = 'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
A = 'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"'
C15 = 'xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"'

PART = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace {C} {A} {C15}><c:style val="2"/><c:chart>
<c:title><c:tx><c:strRef><c:f>Data!$B$1</c:f><c:strCache><c:ptCount val="1"/><c:pt idx="0">
<c:v>Sales</c:v></c:pt></c:strCache></c:strRef></c:tx><c:overlay val="0"/></c:title>
<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>
<c:barChart><c:barDir val="col"/><c:grouping val="clustered"/><c:varyColors val="0"/>
<c:ser><c:idx val="0"/><c:order val="0"/><c:tx><c:v>Typed</c:v></c:tx><c:spPr><a:noFill/>
</c:spPr>
<c:cat><c:multiLvlStrRef><c:f>Data!$A$2:$B$4</c:f><c:multiLvlStrCache><c:ptCount val="3"/>
<c:lvl><c:pt idx="0"><c:v>a</c:v></c:pt><c:pt idx="2"><c:v>c</c:v></c:pt></c:lvl><c:lvl>
<c:pt idx="0"><c:v>Q1</c:v></c:pt></c:lvl></c:multiLvlStrCache></c:multiLvlStrRef></c:cat>
<c:val><c:numRef><c:f>Data!$C$2:$C$4</c:f><c:numCache><c:formatCode>General</c:formatCode>
<c:ptCount val="2000000000"/><c:pt idx="0"><c:v>1.5</c:v></c:pt><c:pt idx="2" formatCode="0%">
<c:v>#N/A</c:v></c:pt></c:numCache></c:numRef></c:val>
<c:extLst><c:ext uri="{{02D57815-91ED-43cb-92C2-25804820EDAC}}"><c15:filteredSeriesTitle>
<c15:tx><c:strRef><c15:f>Data!$D$1</c15:f></c:strRef></c15:tx></c15:filteredSeriesTitle>
</c:ext></c:extLst>
</c:ser><c:gapWidth val="219"/><c:overlap val="-27"/><c:axId val="10"/><c:axId val="20"/>
</c:barChart>
<c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling>
<c:delete val="0"/><c:axPos val="b"/><c:crossAx val="20"/></c:catAx>
<c:valAx><c:axId val="20"/><c:scaling><c:orientation val="maxMin"/><c:max val="100"/>
<c:min val="-5"/></c:scaling><c:delete/><c:axPos val="l"/>
<c:numFmt formatCode="0.0" sourceLinked="0"/><c:crossAx val="10"/></c:valAx>
</c:plotArea><c:legend><c:legendPos val="r"/><c:overlay val="0"/></c:legend><c:plotVisOnly/>
<c:dispBlanksAs val="gap"/></c:chart>
<c:txPr><a:bodyPr/></c:txPr></c:chartSpace>""".encode()


def _chart(data: bytes = PART) -> xlio.Chart:
    return _charts.read_chart(data, "xl/charts/chart1.xml", 10**6)


def test_a_chart_reads_as_the_file_says():
    chart = _chart()
    (group,) = chart.groups
    assert (group.type, group.bar_dir, group.grouping, group.vary_colors) == (
        "barChart", "col", "clustered", False)  # fmt: skip
    assert (group.gap_width, group.overlap, group.ax_ids) == (219, -27, (10, 20))
    (series,) = group.series
    assert (series.idx, series.order) == (0, 0)
    assert (series.tx.type, series.tx.text) == ("v", "Typed")
    assert series.val.reference == "Data!$C$2:$C$4"
    assert series.val.cache == NumCache("General", 2000000000, (
        CachePoint(0, "1.5", 1.5), CachePoint(2, "#N/A", None, "0%")))  # fmt: skip
    assert series.cat.type == "multiLvlStrRef"
    assert series.cat.cache == MultiLevelStrCache(3, (
        (CachePoint(0, "a"), CachePoint(2, "c")), (CachePoint(0, "Q1"),)))  # fmt: skip
    assert chart.title.tx.cache == StrCache(1, (CachePoint(0, "Sales"),))
    assert (chart.title.rich, chart.title.overlay, chart.auto_title_deleted) == (
        False,
        False,
        False,
    )
    cat, val = chart.axes
    assert (cat.type, cat.ax_id, cat.cross_ax, cat.ax_pos, cat.orientation) == (
        "catAx", 10, 20, "b", "minMax")  # fmt: skip
    assert (val.delete, val.num_fmt, val.source_linked, val.min, val.max, val.orientation) == (
        True, "0.0", False, -5.0, 100.0, "maxMin")  # fmt: skip
    assert (chart.legend, chart.legend_pos, chart.plot_vis_only, chart.disp_blanks_as) == (
        True,
        "r",
        True,
        "gap",
    )
    # The part writes <c:plotVisOnly/> with no val. Excel takes such an element as if the setting
    # were left out (capture chart_bare_values), and shows a setting left out as on, except in a
    # workbook that says Excel 2007 saved it, where it is off (capture chart_left_out). The part
    # is read here as from a workbook that does not say so: plot_vis_only is True.
    assert chart.style == 2
    assert (series.line, series.marker, series.smooth, chart.legend_overlay) == (
        None, None, None, False)  # fmt: skip


def test_every_reference_is_listed_with_its_place_extensions_included():
    places = {r.where: r.text for r in _chart().references}
    assert places == {
        "chart/title/tx/strRef/f": "Data!$B$1",
        "chart/plotArea/barChart/ser/cat/multiLvlStrRef/f": "Data!$A$2:$B$4",
        "chart/plotArea/barChart/ser/val/numRef/f": "Data!$C$2:$C$4",
        "chart/plotArea/barChart/ser/extLst/ext/c15:filteredSeriesTitle/c15:tx/strRef/c15:f": (
            "Data!$D$1"
        ),
    }


def test_what_is_not_modeled_is_listed_by_its_place():
    paths = {u.path for u in _chart().unparsed}
    assert "chartSpace/chart/plotArea/barChart/ser/extLst" in paths
    # the plot area's layout without a manual one, a series' fill and the chart's text: modeled
    assert not {"chartSpace/chart/plotArea/layout", "chartSpace/chart/plotArea/barChart/ser/spPr",
                "chartSpace/txPr"} & paths  # fmt: skip
    assert not {p for p in paths if p.endswith(("/smooth", "/overlay"))}


def test_each_place_is_its_element_s_bytes():
    data = PART.replace(b"<c:delete/>", b'<c:delete a="x>y"/>')
    _, places = _charts.spans(data, "p")
    assert data[slice(*places["chart/plotArea/valAx/delete"])] == b'<c:delete a="x>y"/>'
    for start, end in places.values():
        assert data[start : start + 1] == b"<"
        assert data[end - 1 : end] == b">"


def test_the_cached_points_count_toward_the_limit():
    with pytest.raises(xlio.LimitError, match="cached points"):
        _charts.read_chart(PART, "xl/charts/chart1.xml", 3)


@pytest.mark.parametrize(
    ("data", "message"),
    [
        (b'<?xml version="1.0"?><!DOCTYPE x []><c:chartSpace ' + C.encode() + b"/>", "DTD"),
        (b"<c:chartSpace " + C.encode() + b"/>", "without its chart"),
        (b"<worksheet/>", "not a chart"),
        (b"<c:chartSpace", "no element found|unclosed"),
    ],
)
def test_a_part_that_is_no_chart_is_refused(data, message):
    with pytest.raises(xlio.PackageError, match=message):
        _chart(data)


def test_a_chartex_part_gives_its_references_and_keeps_the_rest():
    cx = b'<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex">'
    data = cx + b"<cx:chartData><cx:data id='0'><cx:numDim type='val'><cx:f>S!$A$1:$A$3</cx:f>"
    data += b"</cx:numDim></cx:data></cx:chartData><cx:chart/></cx:chartSpace>"
    chart = _chart(data)
    assert chart.chartex
    assert [(r.where, r.text) for r in chart.references] == [
        ("cx:chartData/cx:data/cx:numDim/cx:f", "S!$A$1:$A$3")
    ]
    assert [u.path for u in chart.unparsed] == ["chartSpace/cx:chartData", "chartSpace/cx:chart"]


# Writing ----------------------------------------------------------------------------------------

VAL = "chart/plotArea/barChart/ser/val/numRef/f"


def test_a_reference_set_changes_its_text_alone():
    out = _charts.with_references(PART, "p", {VAL: "'My Data'!$C$2:$C$9&x"})
    assert out == PART.replace(b"Data!$C$2:$C$4", b"'My Data'!$C$2:$C$9&amp;x")


def test_the_same_reference_keeps_its_element_as_stored():
    stored = PART.replace(b"<c:f>Data!$B$1</c:f>", b"<c:f>&quot;A&quot;!$B$1</c:f>")
    assert _charts.with_references(stored, "p", {"chart/title/tx/strRef/f": '"A"!$B$1'}) == stored
    out = _charts.with_references(stored, "p", {"chart/title/tx/strRef/f": '"B"!$B$1'})
    assert b"<c:f>&quot;B&quot;!$B$1</c:f>" in out  # escaped as the element was


def test_an_empty_reference_element_gets_its_text():
    stored = PART.replace(b"<c:f>Data!$C$2:$C$4</c:f>", b"<c:f />")
    assert b"<c:f>Data!$X$1</c:f>" in _charts.with_references(stored, "p", {VAL: "Data!$X$1"})


def test_a_place_without_a_reference_is_refused():
    with pytest.raises(KeyError, match="no reference"):
        _charts.with_references(PART, "p", {"chart/plotArea/barChart/ser/val": "x"})


def test_a_part_in_another_encoding_is_refused():
    data = PART.replace(b'encoding="UTF-8"', b'encoding="UTF-16"')
    with pytest.raises(xlio.PackageError, match="UTF-8"):
        _charts.with_references(data, "p", {VAL: "x"})


# Through the workbook and the editing package ------------------------------------------------


def test_a_sheet_lists_the_charts_its_drawing_shows():
    with xlio.open(DRAWINGS) as book:
        (chart,) = book["Drawings"].charts
        assert chart.part == "xl/charts/chart1.xml"
        assert chart.frame is not None
        assert chart.frame.name == "Chart 4"
        assert [r.text for r in chart.references] == ["Drawings!$A$1:$A$4"]


def _saved(change=None) -> dict[str, bytes]:  # type: ignore[no-untyped-def]
    out = io.BytesIO()
    with xlio.edit.open(DRAWINGS) as package:
        if change is not None:
            change(package)
        package.save_to(out)
    with zipfile.ZipFile(out) as z:
        return {n: z.read(n) for n in z.namelist()}


def test_an_edit_writes_the_reference_it_names_and_nothing_else():
    with zipfile.ZipFile(DRAWINGS) as z:
        stored = {n: z.read(n) for n in z.namelist()}
    part = "xl/charts/chart1.xml"
    same = _saved(lambda p: p.chart(part).set_reference(VAL, "Drawings!$A$1:$A$4"))
    assert same[part] == stored[part]
    moved = _saved(lambda p: p.chart(part).set_reference(VAL, "Drawings!$A$2:$A$5"))
    assert moved[part] == stored[part].replace(b"Drawings!$A$1:$A$4", b"Drawings!$A$2:$A$5")
    assert {n for n in stored if moved[n] != stored[n]} == {part}


def test_a_chart_the_package_lacks_or_a_character_xml_cannot_hold_is_refused():
    with xlio.edit.open(DRAWINGS) as package:
        with pytest.raises(KeyError):
            package.chart("xl/charts/chart9.xml")
        with pytest.raises(ValueError, match="XML cannot"):
            package.chart("xl/charts/chart1.xml").set_reference(VAL, "a\x01")


def test_both_branches_of_an_alternate_frame_are_found():
    anchor = ET.fromstring(
        '<xdr:twoCellAnchor xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/'
        'spreadsheetDrawing" xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"'
        ' xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
        ' xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart"'
        ' xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex">'
        '<mc:AlternateContent><mc:Choice Requires="cx1"><cx:chart r:id="rId2"/></mc:Choice>'
        '<mc:Fallback><c:chart r:id="rId1"/></mc:Fallback></mc:AlternateContent>'
        "<c:chart r:id='rId3'/></xdr:twoCellAnchor>"
    )
    assert _charts.chart_ids(anchor) == [("rId2", "Choice"), ("rId1", "Fallback"), ("rId3", None)]


# Caches, data and extensions written --------------------------------------------------------

SER = "chart/plotArea/barChart/ser"
DataChange = _charts.DataChange


COMPACT = PART.replace(b"\n", b"")  # whitespace between elements is not written again


def _changed(**changes) -> bytes:  # type: ignore[no-untyped-def]
    return _charts.with_changes(COMPACT, "p", **changes)


def test_a_cache_is_written_as_given_its_reference_kept():
    cache = NumCache("0.0", 3, (CachePoint(0, "2", 2.0), CachePoint(2, "0.5", 0.5, "0%")))
    out = _changed(caches={f"{SER}/val": cache})
    written = (b'<c:numCache><c:formatCode>0.0</c:formatCode><c:ptCount val="3"/>'
               b'<c:pt idx="0"><c:v>2</c:v></c:pt><c:pt idx="2" formatCode="0%"><c:v>0.5</c:v>'
               b"</c:pt></c:numCache>")  # fmt: skip
    start = COMPACT.index(b"<c:numCache>")
    end = COMPACT.index(b"</c:numCache>") + len(b"</c:numCache>")
    assert out == COMPACT[:start] + written + COMPACT[end:]
    assert _chart(out).series[0].val.cache == cache


def test_a_cache_given_back_as_read_reproduces_its_bytes():
    chart = _chart()
    caches = {d.where: d.cache for s in chart.series for d in (s.cat, s.val) if d is not None}
    assert _changed(caches=caches) == COMPACT


def test_a_cache_removed_or_added_after_its_reference():
    gone = _changed(caches={f"{SER}/val": None})
    assert b"<c:numCache>" not in gone
    assert b"<c:f>Data!$C$2:$C$4</c:f></c:numRef>" in gone
    back = _charts.with_changes(gone, "p", caches={f"{SER}/val": NumCache(None, 0)})
    assert b'<c:f>Data!$C$2:$C$4</c:f><c:numCache><c:ptCount val="0"/></c:numCache>' in back


def test_a_multi_level_cache_writes_its_levels_in_order():
    cache = MultiLevelStrCache(2, ((CachePoint(0, "a"), CachePoint(1, "b")), ()))
    out = _changed(caches={f"{SER}/cat": cache})
    written = (
        b'<c:multiLvlStrCache><c:ptCount val="2"/><c:lvl><c:pt idx="0"><c:v>a</c:v>'
        b'</c:pt><c:pt idx="1"><c:v>b</c:v></c:pt></c:lvl><c:lvl/></c:multiLvlStrCache>'
    )
    assert written in out


@pytest.mark.parametrize(
    ("cache", "message"),
    [
        (NumCache(None, 3, (CachePoint(1, "1"), CachePoint(1, "2"))), "in order"),
        (NumCache(None, 3, (CachePoint(2, "1"), CachePoint(0, "2"))), "in order"),
        (StrCache(2, (CachePoint(2, "x"),)), "past its count"),
        (StrCache(-1), "below 0"),
    ],
)
def test_a_cache_that_cannot_be_written_is_refused(cache, message):
    with pytest.raises(ValueError, match=message):
        _changed(caches={f"{SER}/val": cache})


def test_a_data_element_is_given_a_new_reference_its_extensions_kept():
    ext = b'</c:numCache><c:extLst><c:ext uri="u"/></c:extLst></c:numRef>'
    stored = COMPACT.replace(b"</c:numCache></c:numRef>", ext)
    lost = DataChange("numRef", "S!#REF!", NumCache("General", 1, (CachePoint(0, "1", 1.0),)))
    out = _charts.with_changes(stored, "p", contents={f"{SER}/val": lost})
    assert (b'<c:val><c:numRef><c:f>S!#REF!</c:f><c:numCache><c:formatCode>General</c:formatCode>'
            b'<c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numCache>'
            b'<c:extLst><c:ext uri="u"/></c:extLst></c:numRef></c:val>') in out  # fmt: skip
    bare = DataChange("numRef", "#REF!", keep_extensions=False)
    out = _charts.with_changes(stored, "p", contents={f"{SER}/val": bare})
    assert b"<c:val><c:numRef><c:f>#REF!</c:f></c:numRef></c:val>" in out


def test_a_data_element_may_hold_another_kind():
    out = _changed(contents={
        f"{SER}/cat": DataChange("multiLvlStrRef", "(S!#REF!,S!#REF!)"),
        f"{SER}/tx": DataChange("strRef", "S!$A$1", StrCache(1, (CachePoint(0, "#REF!"),))),
    })  # fmt: skip
    series = _chart(out).series[0]
    assert (series.cat.type, series.cat.reference, series.cat.cache) == (
        "multiLvlStrRef", "(S!#REF!,S!#REF!)", None)  # fmt: skip
    assert series.tx.cache == StrCache(1, (CachePoint(0, "#REF!"),))
    lit = _changed(contents={f"{SER}/val": DataChange("numLit", cache=NumCache(None, 1, (
        CachePoint(0, "3", 3.0),)))})  # fmt: skip
    assert _chart(lit).series[0].val.type == "numLit"
    named = _changed(contents={f"{SER}/tx": DataChange("v", text="A & B")})
    assert b"<c:tx><c:v>A &amp; B</c:v></c:tx>" in named


@pytest.mark.parametrize(
    "change",
    [DataChange("pivotRef"), DataChange("numLit", cache=StrCache(1)), DataChange("strLit")],
)
def test_a_data_element_s_content_must_be_one_it_can_hold(change):
    with pytest.raises(ValueError, match=r"holds one of|matching cache"):
        _changed(contents={f"{SER}/val": change})


C15_URI = "{02D57815-91ED-43cb-92C2-25804820EDAC}"
C15_NS = {"c15": "http://schemas.microsoft.com/office/drawing/2012/chart"}


def test_an_extension_is_replaced_added_or_removed():
    title = b"<c15:filteredSeriesTitle><c15:tx><c:strRef><c15:f>S!#REF!</c15:f></c:strRef></c15:tx>"
    title += b"</c15:filteredSeriesTitle>"
    ext = _charts.ExtensionChange(C15_URI, title, tuple(C15_NS.items()))
    out = _changed(extensions={(SER, C15_URI): ext})
    assert out.count(b"<c:ext ") == 1
    assert b'<c:ext uri="' + C15_URI.encode() + b'" xmlns:c15=' in out
    assert [r.text for r in _chart(out).references][-1] == "S!#REF!"
    added = _changed(extensions={(SER, "{X}"): _charts.ExtensionChange("{X}", b"<c:x/>")})
    assert added.count(b"<c:ext ") == 2
    gone = _changed(extensions={(SER, C15_URI): None})
    assert b"filteredSeriesTitle" not in gone
    made = _changed(extensions={(f"{SER}/val/numRef", "{X}"): _charts.ExtensionChange(
        "{X}", b"<c:x/>")})  # fmt: skip
    assert b'</c:numCache><c:extLst><c:ext uri="{X}"><c:x/></c:ext></c:extLst></c:numRef>' in made


def test_an_extension_that_is_not_xml_is_refused():
    with pytest.raises(ValueError, match="not XML"):
        _changed(extensions={(SER, "{X}"): _charts.ExtensionChange("{X}", b"<c15:x>")})


def test_two_changes_in_one_element_are_refused():
    with pytest.raises(ValueError, match="meet in one element"):
        _changed(references={VAL: "S!$A$1"}, contents={f"{SER}/val": DataChange("numRef", "x")})


def test_the_editing_package_writes_a_cache_and_nothing_else():
    with zipfile.ZipFile(DRAWINGS) as z:
        stored = {n: z.read(n) for n in z.namelist()}
    part = "xl/charts/chart1.xml"
    with xlio.open(DRAWINGS) as book:
        (chart,) = book["Drawings"].charts
        where = chart.series[0].val.where
        cache = chart.series[0].val.cache
    same = _saved(lambda p: p.chart(part).set_cache(where, cache))
    assert same[part] == stored[part]
    changed = _saved(lambda p: p.chart(part).set_cache(where, NumCache("General", 1, (
        CachePoint(0, "7"),))))  # fmt: skip
    assert {n for n in stored if changed[n] != stored[n]} == {part}
    with pytest.raises(ValueError, match="in order"), xlio.edit.open(DRAWINGS) as package:
        package.chart(part).set_cache(where, NumCache(None, 2, (CachePoint(1, "1"),
                                                                CachePoint(0, "2"))))  # fmt: skip


def test_an_empty_cache_is_one_tag_and_quotes_follow_the_stored_form():
    assert _charts.cache_xml(NumCache(None, None), b"c:") == b"<c:numCache/>"
    stored = COMPACT.replace(b"<c:formatCode>General</c:formatCode>",
                             b"<c:formatCode>&quot;$&quot;#,##0</c:formatCode>")  # fmt: skip
    cache = _chart(stored).series[0].val.cache
    assert cache.format_code == '"$"#,##0'
    assert _charts.with_changes(stored, "p", caches={f"{SER}/val": cache}) == stored
    plain = _charts.with_changes(COMPACT, "p", caches={f"{SER}/val": cache})
    assert b'<c:formatCode>"$"#,##0</c:formatCode>' in plain


def test_empty_tags_follow_the_stored_cache_s_form():
    spaced = COMPACT.replace(b'<c:ptCount val="2000000000"/>', b'<c:ptCount val="2000000000" />')
    cache = _chart(spaced).series[0].val.cache
    assert _charts.with_changes(spaced, "p", caches={f"{SER}/val": cache}) == spaced
    assert _charts.cache_xml(StrCache(None), b"c:", spaced=True) == b"<c:strCache />"


_C15_EXT = '<c:ext uri="{02D57815-91ED-43cb-92C2-25804820EDAC}">'
# Excel's two forms of a range in an extension: a category reference's full range (``fullRef``),
# and a lost reference's form in a reference element with no ``f`` (``formulaRef``)
SQREF_PART = (
    PART.decode()
    .replace(
        "</c:multiLvlStrCache></c:multiLvlStrRef>",
        f"</c:multiLvlStrCache><c:extLst>{_C15_EXT}<c15:fullRef><c15:sqref>Data!$A$2:$B$9"
        "</c15:sqref></c15:fullRef></c:ext></c:extLst></c:multiLvlStrRef>",
    )
    .replace(
        "<c:tx><c:v>Typed</c:v></c:tx>",
        f"<c:tx><c:strRef><c:extLst>{_C15_EXT}<c15:formulaRef><c15:sqref>Data!$E$1"
        "</c15:sqref></c15:formulaRef></c:ext></c:extLst></c:strRef></c:tx>",
    )
    .encode()
)
FULL = "chart/plotArea/barChart/ser/cat/multiLvlStrRef/extLst/ext/c15:fullRef/c15:sqref"
FORMULA = "chart/plotArea/barChart/ser/tx/strRef/extLst/ext/c15:formulaRef/c15:sqref"


def test_an_extension_s_ranges_are_listed_as_references_without_caches():
    found = {r.where: r for r in _chart(SQREF_PART).references}
    assert (found[FULL].text, found[FULL].cache) == ("Data!$A$2:$B$9", None)
    assert (found[FORMULA].text, found[FORMULA].cache) == ("Data!$E$1", None)
    places = [r.where for r in _chart(SQREF_PART).references]
    assert places.index(FORMULA) < places.index(FULL)  # file order


def _with_part(data: bytes) -> bytes:
    """``drawings.xlsx`` with its chart part replaced by ``data``."""
    out = io.BytesIO()
    with zipfile.ZipFile(DRAWINGS) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = data if info.filename == "xl/charts/chart1.xml" else src.read(info)
            dst.writestr(info, body, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()


def _set(data: bytes, references: dict[str, str]) -> bytes:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        for where, text in references.items():
            package.chart("xl/charts/chart1.xml").set_reference(where, text)
        package.save_to(out)
    with zipfile.ZipFile(out) as z:
        return z.read("xl/charts/chart1.xml")


def test_an_extension_s_range_is_set_as_a_reference_is():
    package = _with_part(SQREF_PART)
    every = {r.where: r.text for r in _chart(SQREF_PART).references}
    assert _set(package, every) == SQREF_PART  # each set to its own text: every byte kept
    moved = _set(package, {FULL: "Data!$A$3:$B$10", FORMULA: "#REF!"})
    assert moved == SQREF_PART.replace(b"Data!$A$2:$B$9", b"Data!$A$3:$B$10").replace(
        b"<c15:sqref>Data!$E$1<", b"<c15:sqref>#REF!<"
    )


def _orphaned() -> bytes:
    """``drawings.xlsx`` with its drawing related from no sheet, as in workbooks where a chart
    part is in a drawing no sheet shows."""
    out = io.BytesIO()
    with zipfile.ZipFile(DRAWINGS) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename.startswith("xl/worksheets/_rels/"):
                body = re.sub(rb'<Relationship [^>]*/drawing"[^>]*/>', b"", body)
            elif re.fullmatch(r"xl/worksheets/sheet\d+\.xml", info.filename):
                body = re.sub(rb"<drawing [^>]*/>", b"", body)
            dst.writestr(info, body, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()


def _same(a: xlio.Chart, b: xlio.Chart) -> bool:
    """The same model, the unparsed elements (each read's own) compared by their places."""
    return [u.path for u in a.unparsed] == [u.path for u in b.unparsed] and dataclasses.replace(
        a, unparsed=(), frame=None, branch=None
    ) == dataclasses.replace(b, unparsed=(), frame=None, branch=None)


def test_a_chart_part_is_read_by_its_name_shown_or_not():
    with xlio.open(DRAWINGS) as book:
        (shown,) = book["Drawings"].charts
        read = book.chart("xl/charts/chart1.xml")
        assert (read.frame, read.branch) == (None, None)
        assert _same(read, shown)
    with xlio.open(io.BytesIO(_orphaned())) as book:
        assert not [c for s in book.sheets for c in s.charts]
        alone = book.chart("xl/charts/chart1.xml")
        assert _same(alone, read)
        assert [r.text for r in alone.references] == ["Drawings!$A$1:$A$4"]


def test_a_chart_read_by_its_name_moves_through_the_edit():
    out = io.BytesIO()
    with xlio.open(io.BytesIO(_orphaned())) as book:
        (ref,) = book.chart("xl/charts/chart1.xml").references
    with xlio.edit.open(io.BytesIO(_orphaned())) as package:
        package.chart("xl/charts/chart1.xml").set_reference(ref.where, "Drawings!$A$2:$A$5")
        package.save_to(out)
    with xlio.open(out) as book:
        (moved,) = book.chart("xl/charts/chart1.xml").references
        assert moved.text == "Drawings!$A$2:$A$5"


def test_a_chartex_part_is_read_by_its_name_as_a_sheet_reads_it():
    cx = b'<cx:chartSpace xmlns:cx="http://schemas.microsoft.com/office/drawing/2014/chartex">'
    cx += b"<cx:chartData><cx:data id='0'><cx:numDim type='val'><cx:f>S!$A$1:$A$3</cx:f>"
    cx += b"</cx:numDim></cx:data></cx:chartData><cx:chart/></cx:chartSpace>"
    with xlio.open(io.BytesIO(_with_part(cx))) as book:
        (shown,) = book["Drawings"].charts
        read = book.chart("xl/charts/chart1.xml")
        assert read.chartex
        assert (read.frame, read.branch) == (None, None)
        assert _same(read, shown)


def test_a_name_that_is_no_part_or_no_chart_is_refused():
    with xlio.open(DRAWINGS) as book:
        with pytest.raises(KeyError):
            book.chart("xl/charts/chart9.xml")
        with pytest.raises(xlio.PackageError, match="not a chart"):
            book.chart("xl/workbook.xml")


# What drawing a chart needs: looks, text, layout, axis settings, labels, the other kinds ------

_LOOK = f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<c:chartSpace {C} {A}><c:roundedCorners val="0"/><c:chart>
<c:title><c:tx><c:rich><a:bodyPr rot="0"/><a:p><a:pPr><a:defRPr sz="1400" b="1"/></a:pPr><a:r>
<a:rPr lang="en-US" i="1"/><a:t>Sales</a:t></a:r></a:p></c:rich></c:tx><c:layout><c:manualLayout>
<c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.25"/><c:y val="0.02"/></c:manualLayout>
</c:layout><c:overlay val="0"/></c:title>
<c:plotArea><c:layout><c:manualLayout><c:layoutTarget val="inner"/><c:xMode val="edge"/>
<c:yMode val="edge"/><c:x val="0.1"/><c:y val="0.2"/><c:w val="0.7"/><c:h val="0.6"/>
</c:manualLayout></c:layout>
<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>
<c:ser><c:idx val="0"/><c:order val="0"/><c:dPt><c:idx val="1"/><c:marker><c:symbol val="square"/>
</c:marker><c:spPr><a:ln w="12700"><a:solidFill><a:srgbClr val="FF0000"/></a:solidFill></a:ln>
</c:spPr></c:dPt><c:dLbls><c:dLbl><c:idx val="2"/><c:delete val="1"/></c:dLbl>
<c:numFmt formatCode="0.0" sourceLinked="0"/><c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="800"/>
</a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr><c:dLblPos val="t"/><c:showLegendKey val="0"/>
<c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/>
<c:showBubbleSize val="0"/><c:separator>; </c:separator></c:dLbls>
<c:val><c:numLit><c:ptCount val="1"/><c:pt idx="0"><c:v>1</c:v></c:pt></c:numLit></c:val>
</c:ser><c:dropLines/><c:hiLowLines><c:spPr><a:ln w="9525"/></c:spPr></c:hiLowLines>
<c:upDownBars><c:gapWidth val="120"/><c:upBars/><c:downBars><c:spPr><a:solidFill>
<a:srgbClr val="000000"/></a:solidFill></c:spPr></c:downBars></c:upDownBars>
<c:marker val="1"/><c:axId val="10"/><c:axId val="20"/></c:lineChart>
<c:catAx><c:axId val="10"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>
<c:axPos val="b"/><c:title><c:overlay val="0"/><c:txPr><a:bodyPr rot="-5400000"/><a:p><a:pPr>
<a:defRPr sz="1000"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr></c:title>
<c:majorTickMark val="out"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>
<c:spPr><a:ln w="9525"><a:solidFill><a:schemeClr val="tx1"/></a:solidFill></a:ln></c:spPr>
<c:txPr><a:bodyPr rot="-2700000"/><a:p><a:pPr><a:defRPr sz="900"><a:latin typeface="Arial"/>
</a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr><c:crossAx val="20"/>
<c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/>
<c:tickLblSkip val="2"/><c:tickMarkSkip val="1"/><c:noMultiLvlLbl val="0"/></c:catAx>
<c:valAx><c:axId val="20"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/>
<c:axPos val="l"/><c:majorGridlines><c:spPr><a:ln w="9525"/></c:spPr></c:majorGridlines>
<c:minorGridlines/><c:numFmt formatCode="General" sourceLinked="1"/><c:crossAx val="10"/>
<c:crossesAt val="2.5"/><c:crossBetween val="midCat"/><c:majorUnit val="5"/><c:minorUnit val="1"/>
</c:valAx><c:spPr><a:noFill/></c:spPr></c:plotArea>
<c:legend><c:legendPos val="b"/><c:legendEntry><c:idx val="0"/><c:delete val="1"/></c:legendEntry>
<c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.8"/>
<c:y val="0.9"/></c:manualLayout></c:layout><c:overlay val="0"/><c:txPr><a:bodyPr/><a:p><a:pPr>
<a:defRPr sz="900"/></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr></c:legend>
<c:plotVisOnly val="1"/></c:chart><c:spPr><a:solidFill><a:schemeClr val="bg1"/></a:solidFill>
<a:effectLst><a:outerShdw blurRad="50800"/></a:effectLst><a:scene3d/></c:spPr>
<c:txPr><a:bodyPr/><a:p><a:pPr><a:defRPr sz="1000"/></a:pPr><a:endParaRPr lang="en-US"/></a:p>
</c:txPr></c:chartSpace>""".encode()


def _size(look: xlio.ChartFormat | None) -> float | None:
    assert look is not None
    assert look.text is not None
    props = look.text.paragraphs[0].properties
    assert props is not None
    assert props.defaults is not None
    return props.defaults.size


def test_the_chart_area_plot_area_and_legend_read_their_look_and_layout():
    chart = _chart(_LOOK)
    assert chart.rounded_corners is False
    assert chart.format is not None
    assert chart.format.fill is not None
    assert (chart.format.fill.kind, chart.format.effects, _size(chart.format)) == (
        "solidFill", ("outerShdw",), 10.0)  # fmt: skip
    assert chart.format.shadow is not None
    assert chart.format.shadow.blur == 50800
    assert chart.plot_format is not None
    assert chart.plot_format.fill is not None
    assert chart.plot_format.fill.kind == "noFill"
    assert chart.plot_layout == xlio.ChartLayout("inner", "edge", "edge", None, None,
                                                 .1, .2, .7, .6)  # fmt: skip
    assert chart.legend_layout == xlio.ChartLayout(None, "edge", "edge", x=0.8, y=0.9)
    assert _size(chart.legend_format) == 9.0
    assert chart.legend_entries == (xlio.ChartLegendEntry(0, True),)
    paths = {u.path for u in chart.unparsed}
    assert "chartSpace/spPr/a:scene3d" in paths  # a look not modeled, listed
    assert not {p for p in paths if "layout" in p or "legendEntry" in p or p.endswith("Pr")}


def test_a_title_reads_its_runs_look_and_layout():
    chart = _chart(_LOOK)
    assert chart.title is not None
    assert chart.title.rich_text is not None
    (paragraph,) = chart.title.rich_text.paragraphs
    assert paragraph.properties is not None
    assert paragraph.properties.defaults is not None
    assert (paragraph.properties.defaults.size, paragraph.properties.defaults.bold) == (14.0, True)
    assert paragraph.runs[0].properties is not None
    assert paragraph.runs[0].properties.italic
    assert chart.title.layout == xlio.ChartLayout(None, "edge", "edge", x=0.25, y=0.02)
    (cat, _) = chart.axes
    assert cat.title is not None
    assert cat.title.rich_text is None
    assert cat.title.format is not None
    assert cat.title.format.text is not None
    assert cat.title.format.text.rotation == -90.0


def test_an_axis_reads_its_units_gridlines_ticks_and_labels():
    cat, val = _chart(_LOOK).axes
    assert (cat.major_tick_mark, cat.minor_tick_mark, cat.tick_lbl_pos, cat.crosses, cat.auto,
            cat.lbl_algn, cat.lbl_offset, cat.tick_lbl_skip, cat.tick_mark_skip,
            cat.no_multi_lvl_lbl) == ("out", "none", "low", "autoZero", True, "ctr", 100, 2, 1,
                                      False)  # fmt: skip
    assert cat.format is not None
    assert cat.format.line is not None
    assert cat.format.line.width == 9525
    assert cat.format.text is not None
    assert cat.format.text.rotation == -45.0
    props = cat.format.text.paragraphs[0].properties
    assert props is not None
    assert props.defaults is not None
    assert props.defaults.latin == "Arial"
    assert (cat.major_gridlines, cat.major_unit) == (None, None)
    assert (val.major_unit, val.minor_unit, val.crosses_at, val.cross_between) == (
        5.0, 1.0, 2.5, "midCat")  # fmt: skip
    assert val.major_gridlines is not None
    assert val.major_gridlines.line is not None
    assert val.minor_gridlines == xlio.ChartFormat()  # shown, without a look of its own


def test_data_labels_and_points_read_as_stored():
    (group,) = _chart(_LOOK).groups
    (series,) = group.series
    labels = series.data_labels
    assert labels is not None
    assert (labels.position, labels.show_val, labels.show_cat_name, labels.separator,
            labels.num_fmt, labels.source_linked, _size(labels.format)) == (
        "t", True, False, "; ", "0.0", False, 8.0)  # fmt: skip
    (point_label,) = labels.points
    assert (point_label.idx, point_label.delete) == (2, True)
    (point,) = series.points
    assert point.idx == 1
    assert point.marker is not None
    assert point.marker.symbol == "square"
    assert point.format is not None
    assert point.format.line is not None
    assert (group.data_labels, group.marker) == (None, True)


def test_a_line_group_reads_its_lines_and_bars():
    (group,) = _chart(_LOOK).groups
    assert group.drop_lines == xlio.ChartFormat()
    assert group.hi_low_lines is not None
    assert group.hi_low_lines.line is not None
    bars = group.up_down_bars
    assert bars is not None
    assert (bars.gap_width, bars.up) == (120, xlio.ChartFormat())
    assert bars.down is not None
    assert bars.down.fill is not None


@pytest.mark.parametrize(
    ("group", "settings"),
    [('<c:doughnutChart><c:varyColors val="1"/><c:firstSliceAng val="90"/><c:holeSize val="50"/>'
      "</c:doughnutChart>", {"first_slice_ang": 90, "hole_size": 50}),
     ('<c:radarChart><c:radarStyle val="filled"/><c:varyColors val="0"/><c:axId val="1"/>'
      '<c:axId val="2"/></c:radarChart>', {"radar_style": "filled"}),
     ('<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/><c:axId val="1"/>'
      '<c:axId val="2"/></c:scatterChart>', {"scatter_style": "lineMarker"}),
     ('<c:areaChart><c:grouping val="stacked"/><c:varyColors val="0"/><c:dLbls>'
      '<c:showVal val="1"/></c:dLbls><c:axId val="1"/><c:axId val="2"/></c:areaChart>',
      {"grouping": "stacked"})],
)  # fmt: skip
def test_the_other_kinds_read_their_settings(group, settings):
    part = (f'<?xml version="1.0"?><c:chartSpace {C} {A}><c:chart><c:plotArea>{group}'
            "</c:plotArea></c:chart></c:chartSpace>").encode()  # fmt: skip
    chart = _chart(part)
    (read,) = chart.groups
    assert {k: getattr(read, k) for k in settings} == settings
    assert not chart.unparsed
    if read.type == "areaChart":
        assert read.data_labels is not None
        assert read.data_labels.show_val is True


def _time_units(part: bytes, axis: bytes) -> bytes:
    """``part`` with the axis ``axis`` (``dateAx`` or ``catAx``) given all three time units."""
    units = (b'<c:baseTimeUnit val="months"/><c:majorUnit val="2"/><c:majorTimeUnit val="years"/>'
             b'<c:minorUnit val="1"/><c:minorTimeUnit val="days"/>')  # fmt: skip
    head, tail = part.split(b"</c:" + axis + b">", 1)
    head = re.sub(rb"<c:baseTimeUnit [^>]*/>", b"", head)
    at = head.index(b'<c:lblOffset val="100"/>') + len(b'<c:lblOffset val="100"/>')
    return head[:at] + units + head[at:] + b"</c:" + axis + b">" + tail


def test_a_date_axis_gives_its_time_units_and_lists_them_no_more():
    stock = xlio.chart_template("stockChart")
    assert b"<c:baseTimeUnit" in stock
    (axis,) = [a for a in _chart(_time_units(stock, b"dateAx")).axes if a.type == "dateAx"]
    assert (axis.base_time_unit, axis.major_time_unit, axis.minor_time_unit) == (
        "months",
        "years",
        "days",
    )
    assert (axis.major_unit, axis.minor_unit) == (2, 1)
    paths = {u.path for u in _chart(_time_units(stock, b"dateAx")).unparsed}
    assert not {p for p in paths if p.endswith("TimeUnit")}
    (plain,) = [a for a in _chart(stock).axes if a.type == "dateAx"]
    assert (plain.base_time_unit, plain.major_time_unit, plain.minor_time_unit) == (
        "days",
        None,
        None,
    )


def test_time_units_on_another_axis_stay_unparsed():
    bar = _time_units(xlio.chart_template("barChart"), b"catAx")
    chart = _chart(bar)
    (axis,) = [a for a in chart.axes if a.type == "catAx"]
    assert (axis.base_time_unit, axis.major_time_unit, axis.minor_time_unit) == (None, None, None)
    paths = {u.path for u in chart.unparsed}
    assert {f"chartSpace/chart/plotArea/catAx/{n}" for n in
            ("baseTimeUnit", "majorTimeUnit", "minorTimeUnit")} <= paths  # fmt: skip


def test_a_date_axis_s_time_units_are_kept_byte_for_byte_by_a_save_without_edits():
    data = _time_units(xlio.chart_template("stockChart"), b"dateAx")
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(_with_part(data))) as package:
        package.save_to(out)
    with zipfile.ZipFile(out) as z:
        assert z.read("xl/charts/chart1.xml") == data


def test_the_inserted_axis_base_unit_comes_back_through_the_field():
    from tests.test_chart_add import BOOK, BOX

    out = io.BytesIO()
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(xlio.chart_template("barChart"), box=BOX)
        chart = package.chart(added.part)
        points = tuple(xlio.CachePoint(k, str(46023 + 31 * k), 46023.0 + 31 * k, None)
                       for k in range(3))  # fmt: skip
        dates = xlio.NumCache("m/d/yyyy", 3, points)
        chart.set_data("chart/plotArea/barChart/ser/cat", "numRef", reference="One!$A$2:$A$4",
                       cache=dates)  # fmt: skip
        chart.set_inserted_axis("chart/plotArea/catAx")
        package.save_to(out)
    with xlio.open(out) as book:
        (read,) = [c for c in book["One"].charts if c.part == added.part]
    (axis,) = [a for a in read.axes if a.type == "dateAx"]
    assert axis.base_time_unit == "months"  # 31 days apart
