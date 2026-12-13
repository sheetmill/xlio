"""A shape's own properties: geometry, fill, outline with its ends, effects, the outer shadow.

The workbook is ``capture/fixtures.py``'s ``shapes``, saved by Excel 16 for Mac: what Excel keeps
of each form is what is read here.
"""

from __future__ import annotations

import xml.etree.ElementTree as ET
from pathlib import Path

import pytest

import xlio
from xlio._drawing import DrawingColor, DrawingObject
from xlio._shape import _Fill, _LineEnd, _Shadow, _ShapeProps, _Stop, read_shape

SHAPES = Path(__file__).parent / "files" / "excel" / "shapes.xlsx"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


@pytest.fixture(scope="module")
def shapes() -> dict[str, tuple[DrawingObject, _ShapeProps]]:
    sheet = xlio.open(SHAPES)["Shapes"]
    drawing = sheet.drawing
    assert drawing is not None
    parts = sheet._workbook.parts
    rels = {r.id: (r.target, r.target_part, r.external) for r in parts.relationships(drawing.part)}
    out = {}
    for obj in drawing.objects:
        assert obj.element is not None
        assert obj.name is not None
        out[obj.name] = (obj, read_shape(obj.element, rels))
    return out


def srgb(value: str, *modifiers: tuple[str, str | None]) -> DrawingColor:
    return DrawingColor("srgb", value, modifiers=modifiers)


def test_kinds(shapes):
    assert len(shapes) == 13
    assert shapes["arrow line"][0].kind == "connector"
    assert {o.kind for name, (o, _) in shapes.items() if name != "arrow line"} == {"shape"}


def test_solid_rectangle_with_a_dashed_outline_a_macro_and_a_link(shapes):
    props = shapes["solid rect"][1]
    assert props.geometry == "rect"
    assert props.adjustments == ()
    assert props.custom is None
    assert props.fill == _Fill("solid", color=srgb("4472C4"))
    assert props.outline is not None
    line = props.outline.line
    assert (line.width, line.fill, line.color, line.dash) == (9525, "solid", srgb("1F3864"), "dash")
    assert (props.outline.head, props.outline.tail, props.outline.join) == (None, None, None)
    assert props.macro == "[0]!ShapeClicked"
    assert (props.link, props.link_external) == ("https://example.com/shapes", True)
    assert props.shadow is None
    assert props.effects == ()
    assert props.style is None


def test_adjusted_presets(shapes):
    rounded = shapes["round rect"][1]
    assert rounded.geometry == "roundRect"
    assert rounded.adjustments == (("adj", "val 25000"),)
    assert rounded.fill == _Fill(
        "solid", color=DrawingColor("scheme", "accent2", modifiers=(("lumMod", "75000"),))
    )
    assert rounded.outline is None
    assert rounded.macro is None
    assert rounded.link is None
    arrow = shapes["arrow preset"][1]
    assert arrow.geometry == "rightArrow"
    assert arrow.adjustments == (("adj1", "val 50000"), ("adj2", "val 30000"))


def test_no_fill_and_a_double_round_outline_inside(shapes):
    props = shapes["ellipse"][1]
    assert props.geometry == "ellipse"
    assert props.fill == _Fill("none")
    outline = props.outline
    assert outline is not None
    assert (outline.compound, outline.cap, outline.join, outline.alignment) == (
        "dbl", "rnd", "round", "in",
    )  # fmt: skip
    assert outline.line.color == DrawingColor("system", "windowText", "000000")
    assert outline.line.width == 38100


def test_arrowheads(shapes):
    outline = shapes["arrow line"][1].outline
    assert outline is not None
    assert outline.head == _LineEnd("triangle", "med", "lg")
    assert outline.tail == _LineEnd("stealth", "sm", "sm")
    assert (outline.cap, outline.join, outline.line.dash) == ("flat", "miter", "sysDot")
    assert shapes["arrow line"][1].geometry == "straightConnector1"
    line = shapes["plain line"][1].outline
    assert line is not None
    assert line.head is None
    assert line.tail == _LineEnd("oval", None, None)
    assert line.join == "bevel"
    assert line.line.color == DrawingColor("preset", "black")


def test_pattern_fill_and_a_line_without_fill(shapes):
    props = shapes["pattern"][1]
    assert props.fill == _Fill(
        "pattern", pattern="pct50", foreground=srgb("FF0000"), background=srgb("FFFFFF")
    )
    assert props.outline is not None
    assert props.outline.line.fill == "none"


def test_gradients(shapes):
    linear = shapes["linear gradient"][1].fill
    assert linear == _Fill(
        "gradient",
        stops=(
            _Stop(0.0, srgb("FFFF00")),
            _Stop(0.5, srgb("00B050")),
            _Stop(1.0, srgb("0070C0", ("alpha", "60000"))),
        ),
        angle=90.0,
        scaled=True,
        rotate_with_shape=True,
    )
    path = shapes["path gradient"][1].fill
    assert path is not None
    assert (path.path, path.focus, path.angle) == ("circle", (0.5, 0.5, 0.5, 0.5), None)
    assert [s.position for s in path.stops] == [0.0, 1.0]


def test_outer_shadow(shapes):
    props = shapes["shadow"][1]
    assert props.effects == ("outerShdw",)
    assert props.shadow == _Shadow(
        38100, 25400, 45.0, "tl", False, (None, None), (None, None),
        DrawingColor("preset", "black", modifiers=(("alpha", "40000"),)),
    )  # fmt: skip


def test_shadow_among_other_effects(shapes):
    props = shapes["effects"][1]
    assert props.effects == ("glow", "outerShdw", "softEdge")
    shadow = props.shadow
    assert shadow is not None
    assert (shadow.blur, shadow.distance, shadow.direction, shadow.alignment) == (
        50800, 38100, 90.0, "t",
    )  # fmt: skip
    assert shadow.scale == (0.9, 0.9)
    assert shadow.color == srgb("000000", ("alpha", "43137"))


def test_custom_geometry_kept_raw(shapes):
    props = shapes["custom"][1]
    assert props.geometry is None
    assert props.custom is not None
    assert props.custom.tag == f"{{{A}}}custGeom"
    assert props.fill == _Fill("solid", color=srgb("70AD47"))


def test_style_reference_alone(shapes):
    props = shapes["styled"][1]
    assert props.fill is None
    assert props.outline is None
    assert props.effects == ()
    assert props.style is not None
    assert props.style.tag == f"{{{XDR}}}style"


def sp(props: str, attrs: str = "", style: str = "") -> ET.Element:
    return ET.fromstring(
        f'<xdr:sp xmlns:xdr="{XDR}" xmlns:a="{A}" xmlns:r="{R}"{attrs}><xdr:nvSpPr>'
        f'<xdr:cNvPr id="2" name="s"><a:hlinkClick r:id="rId9"/></xdr:cNvPr></xdr:nvSpPr>'
        f"{props}{style}</xdr:sp>"
    )


def test_other_fills_and_a_missing_link():
    blip = read_shape(
        sp('<xdr:spPr><a:blipFill rotWithShape="1"><a:blip/></a:blipFill></xdr:spPr>'), {}
    )
    assert blip.fill is not None
    assert (blip.fill.kind, blip.fill.rotate_with_shape) == (
        "picture",
        True,
    )
    assert blip.link is None  # its relationship is not in the part's
    group = read_shape(sp("<xdr:spPr><a:grpFill/></xdr:spPr>"), {})
    assert group.fill == _Fill("group")


def test_no_properties():
    props = read_shape(sp(""), {"rId9": ("#Sheet2!A1", None, False)})
    assert props == _ShapeProps(link="#Sheet2!A1")


def test_values_that_are_not_numbers_are_none():
    props = read_shape(
        sp(
            '<xdr:spPr><a:gradFill><a:gsLst><a:gs pos="half"><a:srgbClr val="FF0000"/></a:gs>'
            '</a:gsLst><a:lin ang="x"/></a:gradFill><a:ln w="-5"/><a:effectLst>'
            '<a:outerShdw blurRad="1e3" dir="" kx="600000"/></a:effectLst></xdr:spPr>'
        ),
        {},
    )
    assert props.fill is not None
    assert props.fill.stops == (_Stop(None, srgb("FF0000")),)
    assert props.fill.angle is None
    assert props.outline is not None
    assert props.outline.line.width is None
    assert props.shadow is not None
    assert (props.shadow.blur, props.shadow.direction, props.shadow.skew) == (
        None,
        None,
        (10.0, None),
    )


def test_effect_dag():
    props = read_shape(
        sp('<xdr:spPr><a:effectDag><a:outerShdw dist="5"/><a:blur/></a:effectDag></xdr:spPr>'), {}
    )
    assert props.effects == ("outerShdw", "blur")
    assert props.shadow is not None
    assert props.shadow.distance == 5
