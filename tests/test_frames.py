"""Slicers' and timelines' frames in the drawing, as Excel saved them (``tests/files``)."""

from __future__ import annotations

from pathlib import Path

import xlio

FILES = Path(__file__).parent / "files"


def objects(name: str):
    sheet = next(s for s in xlio.open(FILES / name) if s.drawing is not None)
    return sheet.drawing.objects


def test_a_slicer_inside_its_anchors_alternate_content():
    (obj,) = objects("pivot_slicers/all.before.xlsx")
    assert (obj.kind, obj.name, obj.branch) == ("graphicFrame", "Region", "Choice")
    assert obj.alternate is not None
    assert (obj.slicer, obj.timeline) == ("Region", None)


def test_a_timeline_read_as_its_fallback_keeps_its_link():
    (obj,) = objects("pivot_grouped_slicers/group_timeline.0.xlsx")
    assert (obj.kind, obj.name, obj.branch) == ("shape", "", "Fallback")
    assert obj.anchor.kind == "twoCell"
    assert (obj.slicer, obj.timeline) == (None, "Date")


def test_a_picture_has_no_link():
    drawing = xlio.open(FILES / "excel" / "drawings.xlsx")["Drawings"].drawing
    assert all((o.slicer, o.timeline) == (None, None) for o in drawing.objects)


def test_default_slicer_and_timeline_style_names():
    styles = xlio.open(FILES / "pivot_slicers" / "all.before.xlsx").styles
    assert styles.slicer_styles.default_slicer_style == "SlicerStyleLight1"
    assert styles.slicer_styles.styles == ()
    assert styles.timeline_styles.default_timeline_style == "TimeSlicerStyleLight1"
    assert styles.timeline_styles.styles == ()


def test_custom_styles_read_through_the_extension_formats():
    """A slicer element's dxfId indexes x14:dxfs; a timeline element's, x15:dxfs, which this
    file lacks (capture timeline_styles), so it leads nowhere."""
    from tests.test_styles import with_styles

    x14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
    x15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
    styles = (
        '<dxfs count="1"><dxf><font><b/></font></dxf></dxfs><extLst>'
        f'<ext uri="{{46F421CA-312F-682f-3DD2-61675219B42D}}" xmlns:x14="{x14}">'
        '<x14:dxfs count="2">'
        f'<dxf><font><i/></font></dxf><dxf><fill><patternFill><bgColor rgb="FFFF0000"/>'
        f"</patternFill></fill></dxf></x14:dxfs></ext>"
        f'<ext uri="{{EB79DEF2-80B8-43e5-95BD-54CBDDF9020C}}" xmlns:x14="{x14}">'
        f'<x14:slicerStyles defaultSlicerStyle="Mine"><x14:slicerStyle name="Mine">'
        f'<x14:slicerStyleElements><x14:slicerStyleElement type="selectedItemWithData" '
        f'dxfId="1"/><x14:slicerStyleElement type="hoveredSelectedItemWithData" dxfId="7"/>'
        f"</x14:slicerStyleElements></x14:slicerStyle></x14:slicerStyles></ext>"
        f'<ext uri="{{9260A510-F301-46a8-8635-F512D64BE5F5}}" xmlns:x15="{x15}">'
        f'<x15:timelineStyles defaultTimelineStyle="TimeSlicerStyleLight1"><x15:timelineStyle '
        f'name="Line"><x15:timelineStyleElements><x15:timelineStyleElement type="timeLevel" '
        f'dxfId="0"/></x15:timelineStyleElements></x15:timelineStyle></x15:timelineStyles>'
        "</ext></extLst>"
    )
    book = with_styles(styles)
    (mine,) = book.styles.slicer_styles.styles
    first, second = mine.elements
    assert (first.type, first.dxf_id, second.dxf_id, second.dxf) == (
        "selectedItemWithData", 1, 7, None,
    )  # fmt: skip
    assert first.dxf is not None
    assert first.dxf.fill is not None
    (line,) = book.styles.timeline_styles.styles
    assert (line.elements[0].dxf_id, line.elements[0].dxf) == (0, None)


def test_a_custom_timeline_style_as_excel_saved_it():
    """Each element's format in x15:dxfs, numbered in the reverse of the order the elements
    were given (capture timeline_styles; Excel for Windows saved the file)."""
    from capture.timeline_styles import TIMELINE, color

    book = xlio.open(FILES / "excel" / "style_timeline_set.xlsx")
    (probe,) = book.styles.timeline_styles.styles
    assert [e.type for e in probe.elements] == [
        "selectionLabel", "timeLevel", "periodLabel1", "periodLabel2", "selectedTimeBlock",
        "unselectedTimeBlock", "selectedTimeBlockSpace",
    ]  # fmt: skip
    assert [e.dxf_id for e in probe.elements] == list(range(len(TIMELINE) - 1, -1, -1))
    for k, element in enumerate(probe.elements):
        assert element.dxf is not None
        assert element.dxf.fill is not None
        assert element.dxf.fill.background is not None
        v = color(k, 0)
        rgb = f"FF{v & 0xFF:02X}{(v >> 8) & 0xFF:02X}{(v >> 16) & 0xFF:02X}"
        assert element.dxf.fill.background.rgb == rgb


def test_a_custom_slicer_style_as_excel_saved_it():
    book = xlio.open(FILES / "excel" / "style_slicer_set.xlsx")
    (mine,) = book.styles.slicer_styles.styles
    assert mine.name == "Mine"
    unselected, selected = mine.elements
    # Excel renumbered the extension list and the elements together: italic, then the red fill.
    assert (unselected.type, unselected.dxf_id, selected.type, selected.dxf_id) == (
        "unselectedItemWithData", 0, "selectedItemWithData", 1,
    )  # fmt: skip
    assert unselected.dxf is not None
    assert unselected.dxf.font is not None
    assert unselected.dxf.font.italic
    assert selected.dxf is not None
    assert selected.dxf.fill is not None
    assert book.styles.table_style("Mine") is not None  # its whole-table part
    slicer = next(s for s in book if s.drawing is not None).drawing.objects[0]
    assert slicer.slicer == "Region"
