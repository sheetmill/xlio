"""A shape's own properties: geometry, fill, outline with its ends, effects, the outer shadow.

The workbook is ``capture/fixtures.py``'s ``shapes``, saved by Excel 16 for Mac: what Excel keeps
of each form is what is read here.
"""

from __future__ import annotations

import xml.etree.ElementTree as ET
from pathlib import Path

import pytest

import xlio
from xlio import (
    DrawingColor,
    DrawingFill,
    DrawingGradientStop,
    DrawingObject,
    DrawingShadow,
    DrawingShape,
    LineEnd,
)
from xlio._drawing import _shape

SHAPES = Path(__file__).parent / "files" / "excel" / "shapes.xlsx"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


@pytest.fixture(scope="module")
def objects() -> dict[str, DrawingObject]:
    drawing = xlio.open(SHAPES)["Shapes"].drawing
    assert drawing is not None
    return {o.name or "": o for o in drawing.objects}


@pytest.fixture(scope="module")
def shapes(objects) -> dict[str, DrawingShape]:
    out = {}
    for name, obj in objects.items():
        assert obj.shape is not None
        out[name] = obj.shape
    return out


def srgb(value: str, *modifiers: tuple[str, str | None]) -> DrawingColor:
    return DrawingColor("srgbClr", value, modifiers=modifiers)


def test_kinds(objects):
    assert len(objects) == 13
    assert objects["arrow line"].kind == "connector"
    assert {o.kind for name, o in objects.items() if name != "arrow line"} == {"shape"}


def test_pictures_have_no_shape():
    drawing = xlio.open(Path(SHAPES.parent, "drawings.xlsx"))["Drawings"].drawing
    assert drawing is not None
    kinds = {o.kind: o.shape for o in drawing.objects}
    assert (kinds["picture"], kinds["chart"]) == (None, None)
    assert kinds["shape"] is not None
    assert kinds["shape"].geometry == "rect"


def test_solid_rectangle_with_a_dashed_outline_a_macro_and_a_link(shapes):
    props = shapes["solid rect"]
    assert props.geometry == "rect"
    assert props.adjustments == ()
    assert props.custom_geometry is None
    assert props.fill == DrawingFill("solidFill", color=srgb("4472C4"))
    line = props.outline
    assert line is not None
    assert (line.width, line.fill, line.color, line.dash) == (
        9525, "solidFill", srgb("1F3864"), "dash",
    )  # fmt: skip
    assert (line.head, line.tail, line.join, line.cap) == (None, None, None, None)
    assert props.macro == "[0]!ShapeClicked"
    assert (props.link, props.link_external) == ("https://example.com/shapes", True)
    assert props.shadow is None
    assert props.effects == ()
    assert props.style is None
    assert (props.text, props.text_link) == (None, None)


def test_adjusted_presets(shapes):
    rounded = shapes["round rect"]
    assert rounded.geometry == "roundRect"
    assert rounded.adjustments == (("adj", "val 25000"),)
    assert rounded.fill == DrawingFill(
        "solidFill", color=DrawingColor("schemeClr", "accent2", modifiers=(("lumMod", "75000"),))
    )
    assert (rounded.outline, rounded.macro, rounded.link) == (None, None, None)
    arrow = shapes["arrow preset"]
    assert arrow.geometry == "rightArrow"
    assert arrow.adjustments == (("adj1", "val 50000"), ("adj2", "val 30000"))


def test_no_fill_and_a_double_round_outline_inside(shapes):
    props = shapes["ellipse"]
    assert props.geometry == "ellipse"
    assert props.fill == DrawingFill("noFill")
    line = props.outline
    assert line is not None
    assert (line.compound, line.cap, line.join, line.alignment) == ("dbl", "rnd", "round", "in")
    assert line.color == DrawingColor("sysClr", "windowText", "000000")
    assert line.width == 38100


def test_arrowheads(shapes):
    line = shapes["arrow line"].outline
    assert line is not None
    assert line.head == LineEnd("triangle", "med", "lg")
    assert line.tail == LineEnd("stealth", "sm", "sm")
    assert (line.cap, line.join, line.dash) == ("flat", "miter", "sysDot")
    assert shapes["arrow line"].geometry == "straightConnector1"
    plain = shapes["plain line"].outline
    assert plain is not None
    assert plain.head is None
    assert plain.tail == LineEnd("oval", None, None)
    assert plain.join == "bevel"
    assert plain.color == DrawingColor("prstClr", "black")


def test_pattern_fill_and_a_line_without_fill(shapes):
    props = shapes["pattern"]
    assert props.fill == DrawingFill(
        "pattFill", pattern="pct50", foreground=srgb("FF0000"), background=srgb("FFFFFF")
    )
    assert props.outline is not None
    assert props.outline.fill == "noFill"


def test_gradients(shapes):
    assert shapes["linear gradient"].fill == DrawingFill(
        "gradFill",
        stops=(
            DrawingGradientStop(0.0, srgb("FFFF00")),
            DrawingGradientStop(0.5, srgb("00B050")),
            DrawingGradientStop(1.0, srgb("0070C0", ("alpha", "60000"))),
        ),
        angle=90.0,
        scaled=True,
        rotate_with_shape=True,
    )
    path = shapes["path gradient"].fill
    assert path is not None
    assert (path.path, path.focus, path.angle) == ("circle", (0.5, 0.5, 0.5, 0.5), None)
    assert [s.position for s in path.stops] == [0.0, 1.0]


def test_outer_shadow(shapes):
    props = shapes["shadow"]
    assert props.effects == ("outerShdw",)
    assert props.shadow == DrawingShadow(
        38100, 25400, 45.0, "tl", False, (None, None), (None, None),
        DrawingColor("prstClr", "black", modifiers=(("alpha", "40000"),)),
    )  # fmt: skip


def test_shadow_among_other_effects(shapes):
    props = shapes["effects"]
    assert props.effects == ("glow", "outerShdw", "softEdge")
    shadow = props.shadow
    assert shadow is not None
    assert (shadow.blur, shadow.distance, shadow.direction, shadow.alignment) == (
        50800, 38100, 90.0, "t",
    )  # fmt: skip
    assert shadow.scale == (0.9, 0.9)
    assert shadow.color == srgb("000000", ("alpha", "43137"))


def test_custom_geometry_kept_raw(shapes):
    props = shapes["custom"]
    assert props.geometry is None
    assert props.custom_geometry is not None
    assert props.custom_geometry.tag == f"{{{A}}}custGeom"
    assert props.fill == DrawingFill("solidFill", color=srgb("70AD47"))


def test_style_reference_alone(shapes):
    props = shapes["styled"]
    assert (props.fill, props.outline, props.effects) == (None, None, ())
    assert props.style is not None
    assert props.style.source is not None
    assert props.style.source.tag == f"{{{XDR}}}style"


# Each typed number of the fixture against the integer the file stores: the value times its
# unit, rounded, gives the stored integer back exactly.
ANGLES = {"ang", "dir", "kx", "ky"}
PERCENTS = {"pos", "sx", "sy", "l", "t", "r", "b"}
LENGTHS = {"w", "blurRad", "dist"}


def stored(shape: DrawingShape) -> list[tuple[str, int, float]]:
    """Each number read, with its attribute and the integer stored for it."""
    out: list[tuple[str, int, float]] = []

    def take(element: ET.Element | None, name: str, value: float | None) -> None:
        if element is not None and element.get(name) is not None:
            assert value is not None
            out.append((name, int(element.get(name) or ""), value))

    fill = shape.fill
    if fill is not None and fill.source is not None:
        take(fill.source.find(f"{{{A}}}lin"), "ang", fill.angle)
        listed = fill.source.find(f"{{{A}}}gsLst")
        for gs, stop in zip(listed if listed is not None else (), fill.stops, strict=True):
            take(gs, "pos", stop.position)
        to = fill.source.find(f"{{{A}}}path/{{{A}}}fillToRect")
        for k, name in enumerate("ltrb"):
            take(to, name, fill.focus[k] if fill.focus else None)
    if shape.outline is not None:
        take(shape.outline.source, "w", shape.outline.width)
    shadow = shape.shadow
    if shadow is not None:
        for name, value in (
            ("blurRad", shadow.blur), ("dist", shadow.distance), ("dir", shadow.direction),
            ("sx", shadow.scale[0]), ("sy", shadow.scale[1]),
            ("kx", shadow.skew[0]), ("ky", shadow.skew[1]),
        ):  # fmt: skip
            take(shadow.source, name, value)
    return out


def test_typed_numbers_give_the_stored_integers_back(shapes):
    seen = set()
    for shape in shapes.values():
        for name, integer, value in stored(shape):
            assert name in ANGLES | PERCENTS | LENGTHS
            unit = 60_000 if name in ANGLES else 100_000 if name in PERCENTS else 1
            assert round(value * unit) == integer, (name, integer, value)
            seen.add(name)
    assert seen == {"ang", "pos", "l", "t", "r", "b", "w", "blurRad", "dist", "dir", "sx", "sy"}


def sp(props: str, rels: dict[str, tuple[str, str | None, bool]] | None = None) -> DrawingShape:
    element = ET.fromstring(
        f'<xdr:sp xmlns:xdr="{XDR}" xmlns:a="{A}" xmlns:r="{R}"><xdr:nvSpPr>'
        f'<xdr:cNvPr id="2" name="s"><a:hlinkClick r:id="rId9"/></xdr:cNvPr></xdr:nvSpPr>'
        f"{props}</xdr:sp>"
    )
    return _shape(element, element.find(f"{{{XDR}}}nvSpPr/{{{XDR}}}cNvPr"), rels or {})


def test_other_fills_and_a_missing_link():
    blip = sp('<xdr:spPr><a:blipFill rotWithShape="1"><a:blip/></a:blipFill></xdr:spPr>')
    assert blip.fill is not None
    assert (blip.fill.kind, blip.fill.rotate_with_shape) == ("blipFill", True)
    assert blip.link is None  # its relationship is not in the part's
    assert sp("<xdr:spPr><a:grpFill/></xdr:spPr>").fill == DrawingFill("grpFill")


def test_no_properties():
    assert sp("", {"rId9": ("#Sheet2!A1", None, False)}) == DrawingShape(link="#Sheet2!A1")


def test_values_that_are_not_numbers_are_none():
    props = sp(
        '<xdr:spPr><a:gradFill><a:gsLst><a:gs pos="half"><a:srgbClr val="FF0000"/></a:gs>'
        '</a:gsLst><a:lin ang="x"/></a:gradFill><a:ln w="-5"/><a:effectLst>'
        '<a:outerShdw blurRad="1e3" dir="" kx="600000"/></a:effectLst></xdr:spPr>'
    )
    assert props.fill is not None
    assert props.fill.stops == (DrawingGradientStop(None, srgb("FF0000")),)
    assert props.fill.angle is None
    assert props.outline is not None
    assert props.outline.width is None
    assert props.shadow is not None
    assert (props.shadow.blur, props.shadow.direction) == (None, None)
    assert props.shadow.skew == (10.0, None)


def test_effect_dag():
    props = sp('<xdr:spPr><a:effectDag><a:outerShdw dist="5"/><a:blur/></a:effectDag></xdr:spPr>')
    assert props.effects == ("outerShdw", "blur")
    assert props.shadow is not None
    assert props.shadow.distance == 5
