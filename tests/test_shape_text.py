"""A shape's text body: its box settings, paragraphs and runs, as Excel 16 for Mac saved them.

The workbook is ``capture/fixtures.py``'s ``shape_text``.
"""

from __future__ import annotations

import xml.etree.ElementTree as ET
from pathlib import Path

import pytest

import xlio
from xlio import (
    DrawingColor,
    DrawingFill,
    DrawingShape,
    TextBody,
    TextRun,
    TextRunProperties,
    TextSpacing,
)
from xlio._drawing import _text_body

TEXT = Path(__file__).parent / "files" / "excel" / "shape_text.xlsx"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"


@pytest.fixture(scope="module")
def bodies() -> dict[str, tuple[DrawingShape, TextBody]]:
    drawing = xlio.open(TEXT)["Text"].drawing
    assert drawing is not None
    out = {}
    for obj in drawing.objects:
        assert obj.shape is not None
        assert obj.shape.text is not None
        out[obj.name or ""] = (obj.shape, obj.shape.text)
    return out


def test_plain(bodies):
    shape, body = bodies["plain"]
    assert shape.text_link is None  # stored empty
    assert (body.anchor, body.wrap, body.vertical_overflow) == ("t", "square", "clip")
    assert body.insets == (None, None, None, None)
    (paragraph,) = body.paragraphs
    assert paragraph.properties is None
    (run,) = paragraph.runs
    assert (run.kind, run.text) == ("r", "Plain text")
    assert run.properties is not None
    assert run.properties.size == 11.0


def test_insets_anchor_and_run_formats(bodies):
    body = bodies["insets"][1]
    assert body.insets == (0, 45720, 182880, 0)
    assert (body.anchor, body.anchor_center) == ("ctr", True)
    paragraph = body.paragraphs[0]
    assert paragraph.properties is not None
    assert paragraph.properties.alignment == "ctr"
    props = paragraph.runs[0].properties
    assert props == TextRunProperties(
        "Arial", "MS Gothic", "Arial", 14.0, True, True, "sng", "sngStrike", None,
        DrawingFill("solidFill", color=DrawingColor("srgbClr", "C00000")),
    )  # fmt: skip


def test_vertical_text(bodies):
    body = bodies["vertical"][1]
    assert (body.vertical, body.rotation, body.upright) == ("vert270", 90.0, True)
    assert (body.wrap, body.anchor) == ("none", "b")
    assert (body.vertical_overflow, body.horizontal_overflow) == ("overflow", "overflow")


def test_autofits_and_columns(bodies):
    grows = bodies["shape autofit"][1]
    assert (grows.autofit, grows.font_scale, grows.line_spacing_reduction) == (
        "spAutoFit", None, None,
    )  # fmt: skip
    shrunk = bodies["text autofit"][1]
    assert (shrunk.autofit, shrunk.font_scale, shrunk.line_spacing_reduction) == (
        "normAutofit", 0.625, 0.2,
    )  # fmt: skip
    assert (shrunk.columns, shrunk.column_spacing) == (2, 91440)
    assert bodies["plain"][1].autofit is None


def test_paragraphs(bodies):
    body = bodies["paragraphs"][1]
    levels = dict(body.levels)
    assert sorted(levels) == [1, 2]
    assert (levels[1].margin_left, levels[1].indent) == (0, 0)
    assert levels[1].defaults is not None
    assert levels[1].defaults.size == 12.0
    assert levels[2].defaults is not None
    assert (levels[2].defaults.size, levels[2].defaults.italic) == (10.0, True)
    first, bullet, numbered = body.paragraphs
    props = first.properties
    assert props is not None
    assert props.alignment == "r"
    assert props.line_spacing == TextSpacing(1.5, None)
    assert props.space_before == TextSpacing(None, 6.0)
    assert props.space_after == TextSpacing(0.0, None)
    assert [(r.kind, r.text) for r in first.runs] == [
        ("r", "First"), ("br", ""), ("r", "after a break"),
    ]  # fmt: skip
    assert first.runs[2].properties is not None
    assert first.runs[2].properties.baseline == 0.3
    assert bullet.properties is not None
    assert (bullet.properties.level, bullet.properties.margin_left) == (1, 457200)
    assert (bullet.properties.indent, bullet.properties.bullet) == (-228600, "buChar")
    assert bullet.runs[0].properties is not None
    assert bullet.runs[0].properties.highlight == DrawingColor("srgbClr", "FFFF00")
    assert numbered.properties is not None
    assert numbered.properties.bullet == "buAutoNum"
    assert numbered.end is not None
    assert numbered.end.size == 9.0
    assert first.end is None


def test_linked_text(bodies):
    shape, body = bodies["linked"]
    assert shape.text_link == "$A$1"
    (run,) = body.paragraphs[0].runs
    assert run == TextRun("fld", "linked value", run.properties, "TxLink")
    assert run.properties is not None
    assert run.properties.size == 11.0


def test_theme_font(bodies):
    props = bodies["theme font"][1].paragraphs[0].runs[0].properties
    assert props is not None
    assert props.latin == "+mn-lt"
    assert props.fill == DrawingFill(
        "solidFill", color=DrawingColor("schemeClr", "tx1", modifiers=(("lumMod", "75000"),))
    )


def test_empty_paragraph(bodies):
    (paragraph,) = bodies["empty"][1].paragraphs
    assert paragraph.runs == ()
    assert paragraph.end is not None
    assert paragraph.end.size == 11.0


def test_typed_numbers_give_the_stored_integers_back(bodies):
    checks = []
    for _, body in bodies.values():
        assert body.source is not None
        pr = body.source.find(f"{{{A}}}bodyPr")
        assert pr is not None
        if pr.get("rot") is not None:
            checks.append((int(pr.get("rot") or ""), body.rotation, 60_000))
        fit = pr.find(f"{{{A}}}normAutofit")
        if fit is not None:
            checks.append((int(fit.get("fontScale") or ""), body.font_scale, 100_000))
            checks.append(
                (int(fit.get("lnSpcReduction") or ""), body.line_spacing_reduction, 100_000)
            )
        for paragraph in body.paragraphs:
            for run in paragraph.runs:
                props = run.properties
                if props is not None and props.source is not None:
                    for name, value, unit in (
                        ("sz", props.size, 100),
                        ("baseline", props.baseline, 100_000),
                    ):
                        if props.source.get(name) is not None:
                            checks.append((int(props.source.get(name) or ""), value, unit))
    assert len(checks) > 10
    for stored, value, unit in checks:
        assert value is not None
        assert round(value * unit) == stored


def test_a_body_without_properties():
    body = _text_body(
        ET.fromstring(f'<xdr:txBody xmlns:xdr="{XDR}" xmlns:a="{A}"><a:p/></xdr:txBody>')
    )
    assert body.anchor is None
    assert body.levels == ()
    assert len(body.paragraphs) == 1
    assert body.paragraphs[0].runs == ()
