"""Slicers' and timelines' frames in the drawing, as Excel saved them (``tests/files``)."""

from __future__ import annotations

from pathlib import Path

import xlio
from xlio._drawing import _frame_link

FILES = Path(__file__).parent / "files"


def objects(name: str):
    sheet = next(s for s in xlio.open(FILES / name) if s.drawing is not None)
    return sheet.drawing.objects


def test_a_slicer_inside_its_anchors_alternate_content():
    (obj,) = objects("pivot_slicers/all.before.xlsx")
    assert (obj.kind, obj.name, obj.branch) == ("graphicFrame", "Region", "Choice")
    assert obj.alternate is not None
    assert _frame_link(obj) == ("slicer", "Region")


def test_a_timeline_read_as_its_fallback_keeps_its_link():
    (obj,) = objects("pivot_grouped_slicers/group_timeline.0.xlsx")
    assert (obj.kind, obj.name, obj.branch) == ("shape", "", "Fallback")
    assert obj.anchor.kind == "twoCell"
    assert _frame_link(obj) == ("timeline", "Date")


def test_a_picture_has_no_link():
    drawing = xlio.open(FILES / "excel" / "drawings.xlsx")["Drawings"].drawing
    assert all(_frame_link(o) is None for o in drawing.objects)
