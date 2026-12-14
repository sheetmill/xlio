"""A sheet's drawing: its anchored objects in z-order, pictures with their media, and VML.

Anchors are read as written, in EMU (12,700 to a point, as Excel converts them); placing them on
the grid (an offset past its cell is clamped to the cell's far edge, hidden rows shrink a
two-cell box) needs the sheet's geometry and is the consumer's. A two-cell anchor whose ``to``
cell comes before its ``from`` cell is read as Excel repairs it (``Anchor.repaired``).
Objects come in file order, which is their z-order across anchor kinds; an object inside
``mc:AlternateContent`` keeps its place. A linked picture's target is given, never followed.
A group's members are objects of their own, each with its box as fractions of its group's.

Shapes and connectors carry their own properties (:class:`DrawingShape`). Values follow one rule:
strings the file stores are spelled as it stores them (``solidFill``, ``triangle``, ``dbl``;
``ObjectKind`` is a classification of xlio's own), and numbers are typed as Excel reads them:
lengths in EMU, the file's own unit; angles in degrees (the file's 60,000ths); percentages as
fractions (the file's 100,000ths); sizes in points (the file's hundredths), so that the stored
integer is the value times its unit, rounded. An attribute the file leaves out is ``None``: its
default is Excel's to apply, as theme references and color modifiers are.

VML is often not well-formed XML; its shapes (every VML shape element: ``v:shape``, ``v:rect``,
``v:oval``, ...) are read by bounded regular expressions, never by a lenient XML parser.
"""

from __future__ import annotations

import html
import re
import xml.etree.ElementTree as ET
from collections.abc import Mapping
from dataclasses import dataclass, field, replace
from typing import Literal, cast

from xlio._package import LimitError, PackageError
from xlio._types import finite, flag, integer, local

__all__ = [
    "Alternate",
    "Anchor",
    "AnchorKind",
    "Diagram",
    "DiagramShape",
    "Drawing",
    "DrawingColor",
    "DrawingColorKind",
    "DrawingFill",
    "DrawingFillKind",
    "DrawingGradientStop",
    "DrawingLine",
    "DrawingObject",
    "DrawingShadow",
    "DrawingShape",
    "EffectStyle",
    "FontReference",
    "LineEnd",
    "Marker",
    "ObjectKind",
    "Picture",
    "ShapeStyle",
    "StyleReference",
    "TextBody",
    "TextParagraph",
    "TextParagraphProperties",
    "TextRun",
    "TextRunProperties",
    "TextSpacing",
    "Vml",
    "VmlShape",
    "VmlTextRun",
    "read_drawing",
    "read_vml",
]

EMU_PER_POINT = 12_700
A14 = "http://schemas.microsoft.com/office/drawing/2010/main"
SVG = "http://schemas.microsoft.com/office/drawing/2016/SVG/main"
_REL = "/relationships}"
UNDERSTOOD = frozenset({A14})
"""Namespaces whose ``AlternateContent`` choice Excel for Mac was seen drawing:
``a14``; a choice that requires another namespace was not drawn, its fallback was."""

AnchorKind = Literal["twoCell", "oneCell", "absolute"]
ObjectKind = Literal[
    "picture", "shape", "group", "connector", "chart", "graphicFrame", "contentPart", "other"
]
"""A classification of the drawing's objects, in xlio's own words; the element each comes from
is ``xdr:pic`` (``picture``), ``xdr:sp`` (``shape``), ``xdr:grpSp`` (``group``), ``xdr:cxnSp``
(``connector``), ``xdr:graphicFrame`` (``graphicFrame``, or ``chart`` when it holds a chart),
``xdr:contentPart`` (``contentPart``); ``other`` for an anchor holding none of them."""
_KINDS: dict[str, ObjectKind] = {
    "pic": "picture",
    "sp": "shape",
    "grpSp": "group",
    "cxnSp": "connector",
    "graphicFrame": "graphicFrame",
    "contentPart": "contentPart",
}
_EDIT_AS: tuple[AnchorKind, ...] = ("twoCell", "oneCell", "absolute")
DrawingColorKind = Literal["srgbClr", "schemeClr", "sysClr", "prstClr", "hslClr", "scrgbClr"]
_COLOR_KINDS: tuple[DrawingColorKind, ...] = (
    "srgbClr", "schemeClr", "sysClr", "prstClr", "hslClr", "scrgbClr",
)  # fmt: skip
DrawingFillKind = Literal["noFill", "solidFill", "gradFill", "pattFill", "blipFill", "grpFill"]
_FILL_KINDS: tuple[DrawingFillKind, ...] = (
    "noFill", "solidFill", "gradFill", "pattFill", "blipFill", "grpFill",
)  # fmt: skip
_ANGLE = 60_000
_PERCENT = 100_000


@dataclass(frozen=True, slots=True)
class Marker:
    """A corner of an anchor: a cell (0-based, as written) and offsets into it in EMU."""

    column: int
    column_offset: int
    row: int
    row_offset: int

    @property
    def column_offset_points(self) -> float:
        """The column offset in points (EMU ÷ 12,700)."""
        return self.column_offset / EMU_PER_POINT

    @property
    def row_offset_points(self) -> float:
        """The row offset in points."""
        return self.row_offset / EMU_PER_POINT


@dataclass(frozen=True, slots=True)
class Anchor:
    """Where an object is anchored.

    Attributes:
        kind: ``twoCell`` (``from`` and ``to``), ``oneCell`` (``from`` and ``ext``) or
            ``absolute`` (``pos`` and ``ext``).
        from_: The top-left corner, or ``None``.
        to: The bottom-right corner of a two-cell anchor, or ``None``.
        ext: Width and height in EMU, or ``None``.
        pos: Left and top in EMU from the sheet's corner, or ``None``.
        edit_as: How a two-cell anchor moves with later edits, or ``None``; it does not change
            how a loaded file is drawn.
        repaired: The file's anchor ends before it starts, by whole cells on either axis, and
            ``from_`` and ``to`` are as Excel repairs it: the corners swapped on that axis
            (capture ``repair``). Excel asks before repairing a file, and refuses it with alerts
            off; :func:`xlio.check` refuses it.
    """

    kind: AnchorKind
    from_: Marker | None = None
    to: Marker | None = None
    ext: tuple[int, int] | None = None
    pos: tuple[int, int] | None = None
    edit_as: AnchorKind | None = None
    repaired: bool = False


@dataclass(frozen=True, slots=True)
class Alternate:
    """An ``mc:AlternateContent``, raw.

    Its choices come with the namespaces each requires, then its fallback.
    """

    choices: tuple[tuple[frozenset[str], ET.Element], ...]
    fallback: ET.Element | None = None

    def choose(self, understood: frozenset[str] = UNDERSTOOD) -> ET.Element | None:
        """The branch a reader that understands these namespaces takes.

        The first choice whose requirements it meets, else the fallback.
        """
        for requires, element in self.choices:
            if requires <= understood:
                return element
        return self.fallback


@dataclass(frozen=True, slots=True)
class DrawingColor:
    """A DrawingML color as written (``a:srgbClr``, ``a:schemeClr``, ...), with its modifiers.

    Applying the modifiers (``lumMod``, ``lumOff``, ``shade``, ``tint``, ``alpha``, ...) and
    resolving a scheme color through the theme (``Theme.colors``) is the consumer's, as for
    :class:`Color`; the record keeps what the file says.

    Attributes:
        kind: The color's element: ``srgbClr``, ``schemeClr``, ``sysClr``, ``prstClr``,
            ``hslClr`` or ``scrgbClr``.
        value: The ``val`` attribute as written: ``RRGGBB`` for ``srgbClr``, the scheme's
            slot (``accent1``, ``tx1``, ``phClr``, ...), the system color (``windowText``), the
            preset name (``red``); ``None`` for ``hslClr`` and ``scrgbClr``, whose components
            are in ``source``, or when absent.
        last: A system color's ``lastClr`` (the color when the file was saved), or ``None``.
        modifiers: Each modifier's name and ``val`` as written (``None`` for one without, such
            as ``inv``), in file order.
        source: The element as written.
    """

    kind: DrawingColorKind
    value: str | None = None
    last: str | None = None
    modifiers: tuple[tuple[str, str | None], ...] = ()
    source: ET.Element | None = field(default=None, compare=False, repr=False)


@dataclass(frozen=True, slots=True)
class LineEnd:
    """An arrowhead or other end of a line (``a:headEnd``, ``a:tailEnd``), as stored.

    Attributes:
        type: ``none``, ``triangle``, ``stealth``, ``diamond``, ``oval`` or ``arrow``, or
            ``None`` when absent.
        width: ``sm``, ``med`` or ``lg``, or ``None`` when absent.
        length: ``sm``, ``med`` or ``lg``, or ``None`` when absent.
    """

    type: str | None = None
    width: str | None = None
    length: str | None = None


@dataclass(frozen=True, slots=True)
class DrawingLine:
    """An outline (``a:ln``).

    Attributes:
        width: The width in EMU (``w``; 12,700 to a point), or ``None`` when absent or not a
            non-negative integer (the text stays in ``source``).
        fill: The line's fill element: ``solidFill``, ``noFill``, ``gradFill`` or
            ``pattFill``, or ``None`` when it names none (the style's or the default).
        color: A solid fill's color, or ``None``.
        dash: ``a:prstDash``'s value as stored (``solid``, ``dash``, ``sysDot``, ...),
            ``custDash`` for ``a:custDash``, or ``None`` when neither is given.
        source: The ``a:ln`` element.
        head: The end at the line's start (``a:headEnd``), or ``None``.
        tail: The end at the line's finish (``a:tailEnd``), or ``None``.
        compound: ``cmpd`` as stored (``sng``, ``dbl``, ``thickThin``, ``thinThick``,
            ``tri``), or ``None``.
        cap: ``cap`` as stored (``rnd``, ``sq``, ``flat``), or ``None``.
        join: The join's element name (``round``, ``bevel``, ``miter``), or ``None``.
        alignment: ``algn`` as stored (``ctr``, ``in``), or ``None``.
    """

    width: int | None = None
    fill: DrawingFillKind | None = None
    color: DrawingColor | None = None
    dash: str | None = None
    source: ET.Element | None = field(default=None, compare=False, repr=False)
    head: LineEnd | None = None
    tail: LineEnd | None = None
    compound: str | None = None
    cap: str | None = None
    join: str | None = None
    alignment: str | None = None


@dataclass(frozen=True, slots=True)
class DrawingGradientStop:
    """A gradient's stop (``a:gs``).

    Attributes:
        position: Where it stands along the gradient, as a fraction (``pos``), or ``None``
            when absent or not an integer.
        color: Its color, or ``None``.
    """

    position: float | None
    color: DrawingColor | None


@dataclass(frozen=True, slots=True)
class DrawingFill:
    """A shape's fill (``a:solidFill``, ``a:gradFill``, ...).

    Attributes:
        kind: The fill's element: ``noFill``, ``solidFill``, ``gradFill``, ``pattFill``,
            ``blipFill`` (a picture, kept in ``source``) or ``grpFill`` (its group's fill).
        color: A solid fill's color, or ``None``.
        pattern: A pattern fill's preset as stored (``pct50``, ``dkDnDiag``, ...), or ``None``.
        foreground: A pattern's foreground color (``a:fgClr``), or ``None``.
        background: A pattern's background color (``a:bgClr``), or ``None``.
        stops: A gradient's stops in file order.
        angle: A linear gradient's angle in degrees, clockwise (``a:lin ang``), or ``None``.
        scaled: A linear gradient's angle scales with the shape (``a:lin scaled``), or ``None``
            when absent.
        path: A path gradient's kind as stored (``circle``, ``rect``, ``shape``), or ``None``.
        focus: A path gradient's focus rectangle (``a:fillToRect``): left, top, right and
            bottom insets as fractions, each ``None`` when absent; ``None`` without one.
        rotate_with_shape: ``rotWithShape``, or ``None`` when absent.
        source: The fill element.
    """

    kind: DrawingFillKind
    color: DrawingColor | None = None
    pattern: str | None = None
    foreground: DrawingColor | None = None
    background: DrawingColor | None = None
    stops: tuple[DrawingGradientStop, ...] = ()
    angle: float | None = None
    scaled: bool | None = None
    path: str | None = None
    focus: tuple[float | None, float | None, float | None, float | None] | None = None
    rotate_with_shape: bool | None = None
    source: ET.Element | None = field(default=None, compare=False, repr=False)


@dataclass(frozen=True, slots=True)
class DrawingShadow:
    """An outer shadow (``a:outerShdw``).

    Attributes:
        blur: The blur radius in EMU (``blurRad``), or ``None``.
        distance: How far it falls from the shape, in EMU (``dist``), or ``None``.
        direction: The direction it falls in, in degrees clockwise from the right (``dir``),
            or ``None``.
        alignment: ``algn`` as stored (``tl``, ``ctr``, ``b``, ...), or ``None``.
        rotate_with_shape: ``rotWithShape``, or ``None`` when absent.
        scale: Horizontal and vertical scale as fractions (``sx``, ``sy``), each ``None``
            when absent.
        skew: Horizontal and vertical skew in degrees (``kx``, ``ky``), each ``None`` when
            absent.
        color: Its color, or ``None``.
        source: The ``a:outerShdw`` element.
    """

    blur: int | None = None
    distance: int | None = None
    direction: float | None = None
    alignment: str | None = None
    rotate_with_shape: bool | None = None
    scale: tuple[float | None, float | None] = (None, None)
    skew: tuple[float | None, float | None] = (None, None)
    color: DrawingColor | None = None
    source: ET.Element | None = field(default=None, compare=False, repr=False)


@dataclass(frozen=True, slots=True)
class DrawingShape:
    """A shape's or connector's own properties (``xdr:sp``, ``xdr:cxnSp``).

    What the shape's ``spPr`` leaves out comes from its theme style reference (``style``) or
    from Excel's defaults; neither is applied here.

    Attributes:
        geometry: The preset geometry's name as stored (``rect``, ``roundRect``, ``line``,
            ``straightConnector1``, ...), or ``None`` for a custom geometry or none.
        adjustments: The preset's adjustment guides (``a:avLst``): name and formula as stored
            (``("adj", "val 25000")``), in file order.
        custom_geometry: A custom geometry (``a:custGeom``), raw, or ``None``.
        fill: The fill the shape names, or ``None`` (the style's or the default).
        outline: The outline (``a:ln``), or ``None``.
        shadow: The first outer shadow among its effects, or ``None``.
        effects: Its effects by element name in file order, each once (``outerShdw``,
            ``glow``, ``softEdge``, ...), from ``a:effectLst`` or ``a:effectDag``.
        macro: The macro run on a click (``macro``), or ``None`` when absent or empty.
        link: The click's link target (``a:hlinkClick``) as stored, a URL or a place such as
            ``#Sheet2!A1``, or ``None``; never followed.
        link_external: The link's target mode is external.
        style: The theme style reference (``xdr:style``), or ``None``: what the shape's own
            properties leave out comes from the theme's format scheme (``Theme.formats``).
        text: Its text (``xdr:txBody``), or ``None``.
        text_link: The cell its text is linked to (``textlink``, such as ``$A$1``) as
            stored, or ``None`` when absent or empty; the linked text is the body's ``fld``
            run, as saved.
    """

    geometry: str | None = None
    adjustments: tuple[tuple[str, str | None], ...] = ()
    custom_geometry: ET.Element | None = field(default=None, compare=False, repr=False)
    fill: DrawingFill | None = None
    outline: DrawingLine | None = None
    shadow: DrawingShadow | None = None
    effects: tuple[str, ...] = ()
    macro: str | None = None
    link: str | None = None
    link_external: bool = False
    style: ShapeStyle | None = None
    text: TextBody | None = None
    text_link: str | None = None


@dataclass(frozen=True, slots=True)
class DiagramShape:
    """A shape of a diagram's saved drawing (``dsp:sp``), as Excel drew the diagram when it saved.

    Attributes:
        id: ``cNvPr id``, or ``None``.
        name: ``cNvPr name``, or ``None``.
        box: Its left, top, width and height in EMU from the diagram frame's top left (the
            frame is its anchor's box), or ``None`` when its ``a:xfrm`` is absent or not whole.
        text_box: Its text's box (``dsp:txXfrm``), the same way, or ``None``.
        rotation: Clockwise rotation in degrees.
        flip_h: Mirrored horizontally.
        flip_v: Mirrored vertically.
        shape: Its properties, read as a shape's are (geometry, fill, outline, text, style).
        source: The ``dsp:sp`` element.
    """

    id: int | None
    name: str | None
    box: tuple[int, int, int, int] | None
    text_box: tuple[int, int, int, int] | None = None
    rotation: float = 0.0
    flip_h: bool = False
    flip_v: bool = False
    shape: DrawingShape | None = None
    source: ET.Element | None = field(default=None, compare=False, repr=False)


@dataclass(frozen=True, slots=True)
class Diagram:
    """A SmartArt diagram: its parts and the drawing Excel saves beside its data.

    Attributes:
        data_part: The data part (``r:dm``), or ``None``.
        layout_part: The layout part (``r:lo``), or ``None``.
        style_part: The quick style part (``r:qs``), or ``None``.
        colors_part: The colors part (``r:cs``), or ``None``.
        drawing_part: The saved drawing (``dsp:drawing``, named by the data part's
            ``dsp:dataModelExt``), or ``None``.
        shapes: The saved drawing's shapes in z-order, a group's members in its place.
        missing: The kinds of part named but absent from the package, in order: ``data``,
            ``layout``, ``style``, ``colors``, ``drawing``. Nothing is refused.
    """

    data_part: str | None = None
    layout_part: str | None = None
    style_part: str | None = None
    colors_part: str | None = None
    drawing_part: str | None = None
    shapes: tuple[DiagramShape, ...] = ()
    missing: tuple[str, ...] = ()


@dataclass(frozen=True, slots=True)
class Picture:
    """A picture's image and how it is shown.

    Attributes:
        embed_part: The embedded image's part, or ``None``.
        content_type: Its content type (``image/png``), or ``None``.
        link_target: A linked image's target as written (a path or URL), or ``None``. Excel
            loads it on open and, with both, draws it over the embedded one; xlio never
            follows it.
        link_external: The link's target mode is external.
        svg_part: An SVG image (``asvg:svgBlip``), which Excel draws over the embedded one,
            or ``None``.
        crop: Left, top, right and bottom crop as fractions (``a:srcRect``, negative outsets),
            or ``None``.
        rotation: Clockwise rotation in degrees.
        flip_h: Mirrored horizontally (before rotation).
        flip_v: Mirrored vertically.
        line: The outline (``a:ln``) or a style reference (``a:style/a:lnRef``), raw, or ``None``.
        effects: The effects on the picture, by their element names in file order, each once:
            the blip's own (``grayscl``, ``lum``, ``biLevel``, ``duotone``, ``alphaModFix``,
            ...), the artistic effects and corrections of ``a14:imgProps`` (``artisticBlur``,
            ``saturation``, ...), and the shape's ``a:effectLst`` or ``a:effectDag``
            (``outerShdw``, ``glow``, ``reflection``, ``softEdge``, ...). An effect named only
            by a style reference (``a:style/a:effectRef``) is not listed.
        outline: The outline ``a:ln`` read (its width, fill, color and dash), or ``None`` when
            the picture has none; a style reference alone (``a:lnRef``) is in ``line``.
    """

    embed_part: str | None = None
    content_type: str | None = None
    link_target: str | None = None
    link_external: bool = False
    svg_part: str | None = None
    crop: tuple[float, float, float, float] | None = None
    rotation: float = 0.0
    flip_h: bool = False
    flip_v: bool = False
    line: ET.Element | None = field(default=None, compare=False, repr=False)
    effects: tuple[str, ...] = ()
    outline: DrawingLine | None = None


@dataclass(frozen=True, slots=True)
class DrawingObject:
    """An anchored object, in z-order (file order).

    Attributes:
        anchor: Where it is anchored.
        kind: ``picture``, ``shape``, ``group``, ``connector``, ``chart`` (a graphic frame
            holding a chart), ``graphicFrame``, ``contentPart`` or ``other``.
        id: ``cNvPr id``, or ``None``.
        name: ``cNvPr name``, or ``None``.
        description: The alternative text (``descr``), or ``None``.
        title: The title, or ``None``.
        hidden: Not drawn (``cNvPr hidden``).
        picture: For a picture, its image; else ``None``.
        alternate: The ``AlternateContent`` it came from, or ``None``.
        branch: ``Choice`` or ``Fallback``, the ``mc:`` element's name: the branch read, for
            an object from ``AlternateContent``; else ``None``.
        element: The object's element (``xdr:pic``, ``xdr:sp``, ...), or ``None`` when the
            anchor holds none.
        source: The anchor element as written.
        rotation: Clockwise rotation in degrees, from the object's own ``a:xfrm`` (a
            picture's is also ``Picture.rotation``).
        flip_h: Mirrored horizontally (``flipH``).
        flip_v: Mirrored vertically (``flipV``).
        children: A group's members in z-order (file order), each an object of its own:
            pictures, shapes, groups (with their own members), ...; a member from
            ``mc:AlternateContent`` keeps its place. Excel draws a group in its anchor's box,
            whatever the group's ``a:xfrm`` says, under each anchor kind; at a rotation of 90°
            the box is turned about its center, and flips mirror the members (capture
            ``group_place``, both platforms). A member carries its group's anchor.
        frame: For a group's member, its box as fractions of its group's box (left, top, width,
            height, before the group's rotation and flips; before its own rotation), from its
            ``a:xfrm`` by the linear map from the group's child extent (``chOff``, ``chExt``)
            onto the group's box, as Excel draws it; a member may reach past the box, and is
            drawn there. ``None`` for an object not in a group, for a member without an
            ``a:xfrm``, and for every member of a group whose child extent is zero or absent:
            Excel for Mac draws those at their size in EMU from the group's offset, outside
            the anchor's box (capture ``group_place``).
        shape: For a shape or a connector, its own properties; else ``None``.
        slicer: For a slicer's frame, the slicer's name (``sle:slicer``), from whichever
            branch of its ``mc:AlternateContent`` holds it; else ``None``.
        timeline: For a timeline's frame, the timeline's name (``tsle:timeslicer``), from
            whichever branch holds it; else ``None``. A timeline's frame is in a choice that
            requires ``tsle``, which xlio does not take (``UNDERSTOOD``): the object read is
            its fallback, a placeholder shape whose own name is empty, and this field tells
            it is a timeline.
        diagram: For a SmartArt diagram's frame, its parts and saved drawing; else ``None``.
    """

    anchor: Anchor
    kind: ObjectKind
    id: int | None = None
    name: str | None = None
    description: str | None = None
    title: str | None = None
    hidden: bool = False
    picture: Picture | None = None
    alternate: Alternate | None = None
    branch: Literal["Choice", "Fallback"] | None = None
    element: ET.Element | None = field(default=None, compare=False, repr=False)
    source: ET.Element | None = field(default=None, compare=False, repr=False)
    rotation: float = 0.0
    flip_h: bool = False
    flip_v: bool = False
    children: tuple[DrawingObject, ...] = ()
    frame: tuple[float, float, float, float] | None = None
    shape: DrawingShape | None = None
    slicer: str | None = None
    timeline: str | None = None
    diagram: Diagram | None = None


@dataclass(frozen=True, slots=True)
class Drawing:
    """A sheet's drawing part: its objects in z-order."""

    part: str
    objects: tuple[DrawingObject, ...] = ()


def _marker(element: ET.Element | None) -> Marker | None:
    if element is None:
        return None
    values = {local(c.tag): (c.text or "").strip() for c in element}
    return Marker(
        integer(values.get("col"), 0) or 0,
        integer(values.get("colOff"), 0) or 0,
        integer(values.get("row"), 0) or 0,
        integer(values.get("rowOff"), 0) or 0,
    )


def _first(element: ET.Element, name: str) -> ET.Element | None:
    return next((c for c in element if local(c.tag) == name), None)


def _deep(element: ET.Element, name: str) -> ET.Element | None:
    return next((e for e in element.iter() if local(e.tag) == name), None)


def _pair(element: ET.Element | None, a: str, b: str) -> tuple[int, int] | None:
    if element is None:
        return None
    return integer(element.get(a), 0) or 0, integer(element.get(b), 0) or 0


def _rel_attr(element: ET.Element, name: str) -> str | None:
    for key, value in element.attrib.items():
        if key.endswith(_REL + name) or key == name:
            return value
    return None


def _picture(
    pic: ET.Element,
    rels: Mapping[str, tuple[str, str | None, bool]],
    content_type: Mapping[str, str | None],
) -> Picture:
    blip = _deep(pic, "blip")
    embed_part = link_target = svg_part = None
    link_external = False
    crop = None
    if blip is not None:
        embed = _rel_attr(blip, "embed")
        if embed is not None and embed in rels:
            embed_part = rels[embed][1]
        link = _rel_attr(blip, "link")
        if link is not None and link in rels:
            link_target, _, link_external = rels[link]
        svg = next((e for e in blip.iter() if e.tag == f"{{{SVG}}}svgBlip"), None)
        if svg is not None:
            svg_id = _rel_attr(svg, "embed")
            svg_part = rels[svg_id][1] if svg_id is not None and svg_id in rels else None
    rect = _deep(pic, "srcRect")
    if rect is not None:
        crop = tuple(finite(rect.get(k), 0.0) / 100_000 for k in ("l", "t", "r", "b"))
    xfrm = _deep(pic, "xfrm")
    ln = _deep(pic, "ln")
    if ln is None:
        style = _deep(pic, "style")
        ln = _first(style, "lnRef") if style is not None else None
    return Picture(
        embed_part,
        content_type.get(embed_part) if embed_part is not None else None,
        link_target,
        link_external,
        svg_part,
        crop,  # type: ignore[arg-type]
        finite(xfrm.get("rot"), 0.0) / 60_000 if xfrm is not None else 0.0,
        flag(xfrm.get("flipH"), False) if xfrm is not None else False,
        flag(xfrm.get("flipV"), False) if xfrm is not None else False,
        ln,
        _effects(pic, blip),
        _line(ln) if ln is not None and local(ln.tag) == "ln" else None,
    )


def _color(element: ET.Element | None) -> DrawingColor | None:
    if element is None:
        return None
    color = next((c for c in element if local(c.tag) in _COLOR_KINDS), None)
    if color is None:
        return None
    return DrawingColor(
        cast(DrawingColorKind, local(color.tag)),
        color.get("val"),
        color.get("lastClr"),
        tuple((local(m.tag), m.get("val")) for m in color if local(m.tag) != "extLst"),
        color,
    )


def _fraction(element: ET.Element, name: str) -> float | None:
    value = integer(element.get(name))
    return value / _PERCENT if value is not None else None


def _degrees(element: ET.Element, name: str) -> float | None:
    value = integer(element.get(name))
    return value / _ANGLE if value is not None else None


def _optional_flag(element: ET.Element, name: str) -> bool | None:
    text = element.get(name)
    return None if text is None else flag(text, False)


def _end(element: ET.Element | None) -> LineEnd | None:
    if element is None:
        return None
    return LineEnd(element.get("type"), element.get("w"), element.get("len"))


def _line(ln: ET.Element) -> DrawingLine:
    fill = next((c for c in ln if local(c.tag) in _FILL_KINDS[:4]), None)
    kind = cast(DrawingFillKind, local(fill.tag)) if fill is not None else None
    dash = _first(ln, "prstDash")
    width = integer(ln.get("w"))
    return DrawingLine(
        width if width is not None and width >= 0 else None,
        kind,
        _color(fill) if fill is not None and kind == "solidFill" else None,
        dash.get("val")
        if dash is not None
        else "custDash"
        if _first(ln, "custDash") is not None
        else None,
        ln,
        _end(_first(ln, "headEnd")),
        _end(_first(ln, "tailEnd")),
        ln.get("cmpd"),
        ln.get("cap"),
        next((local(c.tag) for c in ln if local(c.tag) in ("round", "bevel", "miter")), None),
        ln.get("algn"),
    )


def _fill(element: ET.Element) -> DrawingFill | None:
    """The fill an element names among its children (``a:solidFill``, ...), or ``None``."""
    fill = next((c for c in element if local(c.tag) in _FILL_KINDS), None)
    return _fill_element(fill) if fill is not None else None


def _fill_element(fill: ET.Element) -> DrawingFill:
    """A fill element (``a:solidFill``, ``a:gradFill``, ...) read."""
    kind = cast(DrawingFillKind, local(fill.tag))
    if kind == "solidFill":
        return DrawingFill(kind, color=_color(fill), source=fill)
    if kind == "pattFill":
        return DrawingFill(
            kind,
            pattern=fill.get("prst"),
            foreground=_color(_first(fill, "fgClr")),
            background=_color(_first(fill, "bgClr")),
            source=fill,
        )
    if kind == "gradFill":
        listed = _first(fill, "gsLst")
        stops = tuple(
            DrawingGradientStop(_fraction(gs, "pos"), _color(gs))
            for gs in (listed if listed is not None else ())
            if local(gs.tag) == "gs"
        )
        lin, path = _first(fill, "lin"), _first(fill, "path")
        to = _first(path, "fillToRect") if path is not None else None
        return DrawingFill(
            kind,
            stops=stops,
            angle=_degrees(lin, "ang") if lin is not None else None,
            scaled=_optional_flag(lin, "scaled") if lin is not None else None,
            path=path.get("path") if path is not None else None,
            focus=(
                (_fraction(to, "l"), _fraction(to, "t"), _fraction(to, "r"), _fraction(to, "b"))
                if to is not None
                else None
            ),
            rotate_with_shape=_optional_flag(fill, "rotWithShape"),
            source=fill,
        )
    return DrawingFill(kind, rotate_with_shape=_optional_flag(fill, "rotWithShape"), source=fill)


def _shadow(element: ET.Element) -> DrawingShadow:
    return DrawingShadow(
        integer(element.get("blurRad")),
        integer(element.get("dist")),
        _degrees(element, "dir"),
        element.get("algn"),
        _optional_flag(element, "rotWithShape"),
        (_fraction(element, "sx"), _fraction(element, "sy")),
        (_degrees(element, "kx"), _degrees(element, "ky")),
        _color(element),
        element,
    )


def _shape(
    element: ET.Element,
    props: ET.Element | None,
    rels: Mapping[str, tuple[str, str | None, bool]],
) -> DrawingShape:
    """An ``xdr:sp``'s or ``xdr:cxnSp``'s properties; ``props`` is its ``cNvPr``."""
    sp_pr = _first(element, "spPr")
    if sp_pr is None:
        sp_pr = ET.Element("spPr")
    preset, custom = _first(sp_pr, "prstGeom"), _first(sp_pr, "custGeom")
    listed = _first(preset, "avLst") if preset is not None else None
    adjustments = tuple(
        (gd.get("name") or "", gd.get("fmla"))
        for gd in (listed if listed is not None else ())
        if local(gd.tag) == "gd"
    )
    ln = _first(sp_pr, "ln")
    effects, shadow = _effects_of(sp_pr)
    click = _first(props, "hlinkClick") if props is not None else None
    link_id = _rel_attr(click, "id") if click is not None else None
    target = rels.get(link_id) if link_id else None
    return DrawingShape(
        preset.get("prst") if preset is not None else None,
        adjustments,
        custom,
        _fill(sp_pr),
        _line(ln) if ln is not None else None,
        shadow,
        effects,
        element.get("macro") or None,
        target[0] if target is not None else None,
        target[2] if target is not None else False,
        _shape_style(style) if (style := _first(element, "style")) is not None else None,
        _text_body(body) if (body := _first(element, "txBody")) is not None else None,
        element.get("textlink") or None,
    )


def _effects(pic: ET.Element, blip: ET.Element | None) -> tuple[str, ...]:
    names: list[str] = []
    if blip is not None:
        names += [local(c.tag) for c in blip if local(c.tag) != "extLst"]
        for e in blip.iter(f"{{{A14}}}imgEffect"):
            names += [local(c.tag) for c in e]
    props = _first(pic, "spPr")
    if props is not None:
        for name in ("effectLst", "effectDag"):
            listed = _first(props, name)
            if listed is not None:
                names += [local(c.tag) for c in listed if local(c.tag) != "extLst"]
    return tuple(dict.fromkeys(names))


def _kind(element: ET.Element) -> ObjectKind:
    name = local(element.tag)
    kind = _KINDS.get(name, "other")
    if kind == "graphicFrame" and _deep(element, "chart") is not None:
        return "chart"
    return kind


_OBJECTS = frozenset(_KINDS)


def _own_xfrm(element: ET.Element) -> ET.Element | None:
    """An object's own ``a:xfrm``: in its shape properties, or a graphic frame's own."""
    props = _first(element, "grpSpPr" if local(element.tag) == "grpSp" else "spPr")
    return _first(props, "xfrm") if props is not None else _first(element, "xfrm")


def _alternate(
    element: ET.Element, namespaces: Mapping[str, str]
) -> tuple[Alternate, ET.Element | None, Literal["Choice", "Fallback"]]:
    choices = tuple(
        (_requires(c.get("Requires", ""), namespaces), c)
        for c in element
        if local(c.tag) == "Choice"
    )
    fallback = _first(element, "Fallback")
    alternate = Alternate(choices, fallback)
    chosen = alternate.choose()
    return alternate, chosen, "Fallback" if chosen is fallback else "Choice"


_Member = tuple[ET.Element, Alternate | None, Literal["Choice", "Fallback"] | None]


def _members_of(group: ET.Element, namespaces: Mapping[str, str]) -> list[_Member]:
    """A group's object elements in file order, those of ``mc:AlternateContent`` in place."""
    found: list[_Member] = []
    for child in group:
        name = local(child.tag)
        if name in _OBJECTS:
            found.append((child, None, None))
        elif name == "AlternateContent":
            alternate, chosen, branch = _alternate(child, namespaces)
            found.extend(
                (c, alternate, branch)
                for c in (chosen if chosen is not None else ())
                if local(c.tag) in _OBJECTS
            )
    return found


def _frame(
    xfrm: ET.Element | None, child_off: tuple[int, int], child_ext: tuple[int, int]
) -> tuple[float, float, float, float] | None:
    off = _pair(_first(xfrm, "off"), "x", "y") if xfrm is not None else None
    ext = _pair(_first(xfrm, "ext"), "cx", "cy") if xfrm is not None else None
    if off is None or ext is None:
        return None
    (cx, cy), (cw, ch) = child_off, child_ext
    return ((off[0] - cx) / cw, (off[1] - cy) / ch, ext[0] / cw, ext[1] / ch)


_FRAMES = {"slicer": "slicer", "timeslicer": "timeline"}


def _frame_link(
    element: ET.Element | None, alternate: Alternate | None
) -> tuple[str | None, str | None]:
    """The slicer and the timeline a frame shows, by name, from whichever branch holds it."""
    branches = [element] if element is not None else []
    if alternate is not None:
        held = [e for _, e in alternate.choices]
        if alternate.fallback is not None:
            held.append(alternate.fallback)
        branches += [c for b in held for c in b]  # each branch's objects
    for branch in branches:
        # A frame's own a:graphic/a:graphicData only: a group's subtree is never walked.
        frame = branch if local(branch.tag) == "graphicFrame" else None
        graphic = _first(frame, "graphic") if frame is not None else None
        data = _first(graphic, "graphicData") if graphic is not None else None
        for e in data if data is not None else ():
            kind = _FRAMES.get(local(e.tag)) if isinstance(e.tag, str) else None
            if kind is not None and e.get("name") is not None:
                name = e.get("name")
                return (name, None) if kind == "slicer" else (None, name)
    return None, None


def _built(
    element: ET.Element,
    anchor: Anchor,
    anchor_element: ET.Element,
    rels: Mapping[str, tuple[str, str | None, bool]],
    content_type: Mapping[str, str | None],
    alternate: Alternate | None,
    branch: Literal["Choice", "Fallback"] | None,
    children: tuple[DrawingObject, ...] = (),
    frame: tuple[float, float, float, float] | None = None,
    member: bool = False,
) -> DrawingObject:
    if member:  # by its path: a search of a nested group's subtree would cost its size
        nv = next((c for c in element if local(c.tag).startswith("nv")), None)
        props = _first(nv, "cNvPr") if nv is not None else None
    else:
        props = _deep(element, "cNvPr")
    get = props.get if props is not None else ET.Element("x").get
    kind_of = _kind(element)
    xfrm = _own_xfrm(element)
    return DrawingObject(
        anchor,
        kind_of,
        integer(get("id")),
        get("name"),
        get("descr"),
        get("title"),
        flag(get("hidden"), False),
        _picture(element, rels, content_type) if kind_of == "picture" else None,
        alternate,
        branch,
        element,
        anchor_element,
        finite(xfrm.get("rot"), 0.0) / 60_000 if xfrm is not None else 0.0,
        flag(xfrm.get("flipH"), False) if xfrm is not None else False,
        flag(xfrm.get("flipV"), False) if xfrm is not None else False,
        children,
        frame,
        _shape(element, props, rels) if kind_of in ("shape", "connector") else None,
        *_frame_link(element, alternate),
    )


def _with_members(
    top: ET.Element,
    anchor: Anchor,
    anchor_element: ET.Element,
    rels: Mapping[str, tuple[str, str | None, bool]],
    content_type: Mapping[str, str | None],
    namespaces: Mapping[str, str],
    alternate: Alternate | None,
    branch: Literal["Choice", "Fallback"] | None,
) -> DrawingObject:
    """A top-level object, a group's members built bottom up without recursion."""
    groups = [top] if local(top.tag) == "grpSp" else []
    members: dict[int, list[_Member]] = {}
    k = 0
    while k < len(groups):
        found = members[id(groups[k])] = _members_of(groups[k], namespaces)
        groups.extend(m for m, _, _ in found if local(m.tag) == "grpSp")
        k += 1
    built: dict[int, tuple[DrawingObject, ...]] = {}
    for group in reversed(groups):
        xfrm = _own_xfrm(group)
        child_off = _pair(_first(xfrm, "chOff"), "x", "y") if xfrm is not None else None
        child_ext = _pair(_first(xfrm, "chExt"), "cx", "cy") if xfrm is not None else None
        scaled = child_ext is not None and child_ext[0] != 0 and child_ext[1] != 0
        built[id(group)] = tuple(
            _built(
                m, anchor, anchor_element, rels, content_type, alt, br,
                built.pop(id(m), ()),
                _frame(_own_xfrm(m), child_off or (0, 0), child_ext)  # type: ignore[arg-type]
                if scaled else None,
                member=True,
            )
            for m, alt, br in members[id(group)]
        )  # fmt: skip
    return _built(
        top, anchor, anchor_element, rels, content_type, alternate, branch,
        built.get(id(top), ()),
    )  # fmt: skip


def _object(
    anchor_element: ET.Element,
    rels: Mapping[str, tuple[str, str | None, bool]],
    content_type: Mapping[str, str | None],
    part: str,
    namespaces: Mapping[str, str],
    alternate: Alternate | None = None,
    branch: Literal["Choice", "Fallback"] | None = None,
) -> DrawingObject:
    name = local(anchor_element.tag)
    kind: AnchorKind = (
        "twoCell"
        if name == "twoCellAnchor"
        else "oneCell"
        if name == "oneCellAnchor"
        else "absolute"
    )
    from_ = _marker(_first(anchor_element, "from"))
    to = _marker(_first(anchor_element, "to"))
    repaired = False
    if kind == "twoCell" and from_ is not None and to is not None:
        # Excel repairs an anchor whose to cell comes before its from cell, on either axis, by
        # swapping the corners on that axis; offsets reversed within one cell are kept
        # (capture repair).
        if to.column < from_.column:
            from_, to = (
                replace(from_, column=to.column, column_offset=to.column_offset),
                replace(to, column=from_.column, column_offset=from_.column_offset),
            )
            repaired = True
        if to.row < from_.row:
            from_, to = (
                replace(from_, row=to.row, row_offset=to.row_offset),
                replace(to, row=from_.row, row_offset=from_.row_offset),
            )
            repaired = True
    edit_as = anchor_element.get("editAs")
    anchor = Anchor(
        kind,
        from_,
        to,
        _pair(_first(anchor_element, "ext"), "cx", "cy"),
        _pair(_first(anchor_element, "pos"), "x", "y"),
        next((k for k in _EDIT_AS if k == edit_as), None),
        repaired,
    )
    # The object, or the one an mc:AlternateContent inside the anchor holds (as Excel writes a
    # slicer's or a timeline's frame), taken as a group's members are.
    members = _members_of(anchor_element, namespaces)
    element = members[0][0] if members else None
    if members and members[0][1] is not None:
        alternate, branch = members[0][1], members[0][2]
    if element is None:
        return DrawingObject(
            anchor, "other", alternate=alternate, branch=branch, source=anchor_element
        )
    return _with_members(
        element, anchor, anchor_element, rels, content_type, namespaces, alternate, branch
    )


def _requires(text: str, namespaces: Mapping[str, str]) -> frozenset[str]:
    return frozenset(namespaces.get(prefix, prefix) for prefix in text.split())


def read_drawing(
    data: bytes,
    part: str,
    rels: Mapping[str, tuple[str, str | None, bool]],
    content_type: Mapping[str, str | None],
) -> Drawing:
    """A drawing part's objects.

    Args:
        data: The part's bytes (already checked for a DTD and bounded).
        part: Its name.
        rels: Relationship id → (target as written, target part or ``None``, external).
        content_type: Part name → content type, for the images.

    Raises:
        PackageError: The part is not well-formed.
    """
    namespaces: dict[str, str] = {}
    root: ET.Element | None = None
    parser: ET.XMLPullParser[ET.Element] = ET.XMLPullParser(events=("start-ns", "start"))
    try:
        parser.feed(data)
        parser.close()
    except ET.ParseError as exc:
        raise PackageError(f"{part}: {exc}") from exc
    for pair in parser.read_events():
        event, item = cast(tuple[str, object], pair)
        if event == "start-ns":
            prefix, uri = cast(tuple[str, str], item)
            namespaces.setdefault(prefix, uri)
        elif root is None:
            root = cast(ET.Element, item)
    if root is None:
        raise PackageError(f"{part}: no root element")
    objects = []
    for child in root:
        name = local(child.tag)
        if name in ("twoCellAnchor", "oneCellAnchor", "absoluteAnchor"):
            objects.append(_object(child, rels, content_type, part, namespaces))
        elif name == "AlternateContent":
            alternate, chosen, branch = _alternate(child, namespaces)
            objects.extend(
                _object(anchor, rels, content_type, part, namespaces, alternate, branch)
                for anchor in (chosen if chosen is not None else ())
                if local(anchor.tag) in ("twoCellAnchor", "oneCellAnchor", "absoluteAnchor")
            )
    return Drawing(part, tuple(objects))


# VML -------------------------------------------------------------------------------------------

# Every pattern stops at the next "<", so the scan is linear in the part's size.
_SHAPE_ELEMENTS = (b"shape", b"rect", b"roundrect", b"oval", b"line", b"polyline", b"curve",
                   b"arc", b"image")  # fmt: skip
"""VML's shape elements: each may carry client data (a control or a note). Excel for Mac writes
a drop-down it makes as ``v:rect``, the other controls as ``v:shape`` (capture
``vml_elements``)."""
_SHAPE = re.compile(
    rb"<(?:[A-Za-z_][\w.-]{0,40}:)?(" + b"|".join(_SHAPE_ELEMENTS) + rb")\b([^<>]{0,65536})>"
)
_ATTR = re.compile(rb"""([\w:.-]{1,80})\s*=\s*(?:"([^"]{0,65536})"|'([^']{0,65536})')""")
_CLIENT = re.compile(rb"<(?:[\w.-]{1,40}:)?ClientData\b([^<>]{0,4096})>")
_FIELD = re.compile(
    rb"<(?:[\w.-]{1,40}:)?(Anchor|Visible|Row|Column)\b[^<>]{0,1024}?(/>|>([^<]{0,4096})(?=<|\Z))"
)
_CHILD = re.compile(rb"<(?:[\w.-]{1,40}:)?(fill|stroke|shadow|textbox)\b([^<>]{0,4096})>")
_CLIENT_END = re.compile(rb"</(?:[\w.-]{1,40}:)?ClientData\s*>")
_CLIENT_FIELD = re.compile(
    rb"<(?:[\w.-]{1,40}:)?([A-Za-z_][\w.-]{0,80})\b[^<>]{0,1024}?(/>|>([^<]{0,4096})(?=<|\Z))"
)
_ENDS = {name: re.compile(rb"</(?:[\w.-]{1,40}:)?" + name + rb"\s*>") for name in _SHAPE_ELEMENTS}


@dataclass(frozen=True, slots=True)
class VmlShape:
    """A VML shape: a note's box, a form control, a VML picture.

    Attributes:
        id: The shape's ``id``, or ``None``.
        type: Its ``type`` (``#_x0000_t202`` for a note), or ``None``.
        object_type: ``x:ClientData ObjectType`` (``Note``, ``Button``, ...), or ``None``.
        anchor: ``x:Anchor`` as eight integers (left column, left offset, top row, top offset,
            right column, right offset, bottom row, bottom offset; offsets in VML pixels, one
            a point on the Mac), or ``None``.
        visible: ``x:Visible`` is present (a shown note).
        row: ``x:Row`` (0-based), or ``None``.
        column: ``x:Column`` (0-based), or ``None``.
        style: The ``style`` attribute as written, or ``None``.
        attributes: The shape's attributes as written (``fillcolor``, ``strokecolor``, ...).
        fill: ``v:fill``'s attributes, or ``None``.
        stroke: ``v:stroke``'s attributes, or ``None``.
        shadow: ``v:shadow``'s attributes, or ``None``.
        textbox: ``v:textbox``'s attributes (``inset``, ``style``), or ``None``.
        client_data: ``x:ClientData``'s children, each by its name (``MoveWithCells``,
            ``SizeWithCells``, ``TextHAlign``, ``TextVAlign``, ``AutoFill``, ``Locked``,
            ``LockText``, ``Anchor``, ...) to its text as written, ``""`` for an empty
            element; the first of a name is kept.
        text: The text box's runs (a control's caption, a note's text), in order.
        client_fields: Every child of ``x:ClientData`` by its name and text, in file order,
            repeated names kept (a multiple selection list box's ``Sel`` values).
        tag: The shape's element: its local name as the file spells it (``"rect"``, not
            ``v:rect`` nor the namespaced ``{urn:schemas-microsoft-com:vml}rect``): ``shape``,
            ``rect``, ``roundrect``, ``oval``, ``line``, ``polyline``, ``curve``, ``arc`` or
            ``image``.
            Excel for Mac writes a drop-down it makes as ``v:rect`` (capture ``vml_elements``).
    """

    id: str | None
    type: str | None
    object_type: str | None
    anchor: tuple[int, ...] | None
    visible: bool
    row: int | None
    column: int | None
    style: str | None
    attributes: Mapping[str, str]
    fill: Mapping[str, str] | None = None
    stroke: Mapping[str, str] | None = None
    shadow: Mapping[str, str] | None = None
    textbox: Mapping[str, str] | None = None
    client_data: Mapping[str, str] = field(default_factory=dict)
    text: tuple[VmlTextRun, ...] = ()
    client_fields: tuple[tuple[str, str], ...] = ()
    tag: str = "shape"


@dataclass(frozen=True, slots=True)
class Vml:
    """A VML drawing part: its bytes, and the shapes the extractor found."""

    part: str
    data: bytes = field(repr=False)
    shapes: tuple[VmlShape, ...] = ()


def _attributes(text: bytes) -> dict[str, str]:
    out = {}
    for m in _ATTR.finditer(text):
        value = m[2] if m[2] is not None else m[3]
        out[m[1].decode("utf-8", "replace")] = value.decode("utf-8", "replace")
    return out


def read_vml(data: bytes, part: str, limit: int) -> Vml:
    """A VML part's shapes, read by bounded regular expressions.

    Raises:
        LimitError: The part is larger than ``limit`` (``ReadLimits.max_vml_bytes``).
    """
    if len(data) > limit:
        raise LimitError(f"{part}: VML of {len(data)} bytes, more than the limit of {limit}")
    shapes = []
    for m in _SHAPE.finditer(data):
        attrs = _attributes(m[2])
        start = m.end()
        closed = m[2].rstrip().endswith(b"/")
        end_match = None if closed else _ENDS[m[1]].search(data, start)
        body = data[start : end_match.start()] if end_match is not None else b""
        client = _CLIENT.search(body)
        fields: dict[str, bytes | None] = {}
        for f in _FIELD.finditer(body):
            fields.setdefault(f[1].decode(), f[3])
        anchor = None
        if fields.get("Anchor"):
            numbers = [integer(n.decode(errors="replace")) for n in fields["Anchor"].split(b",")]  # type: ignore[union-attr]
            if len(numbers) == 8 and all(n is not None for n in numbers):
                anchor = tuple(n for n in numbers if n is not None)
        children = {c[1].decode(): _attributes(c[2]) for c in reversed(list(_CHILD.finditer(body)))}
        client_data: dict[str, str] = {}
        if client is not None and not client[1].rstrip().endswith(b"/"):
            close = _CLIENT_END.search(body, client.end())
            region = body[client.end() : close.start() if close is not None else len(body)]
            for f in _CLIENT_FIELD.finditer(region):
                client_data.setdefault(f[1].decode(), (f[3] or b"").decode("utf-8", "replace"))
        row, column = fields.get("Row"), fields.get("Column")
        shapes.append(
            VmlShape(
                attrs.get("id"),
                attrs.get("type"),
                _attributes(client[1]).get("ObjectType") if client is not None else None,
                anchor,
                "Visible" in fields,
                integer(row.decode(errors="replace")) if row else None,
                integer(column.decode(errors="replace")) if column else None,
                attrs.get("style"),
                attrs,
                children.get("fill"),
                children.get("stroke"),
                children.get("shadow"),
                children.get("textbox"),
                client_data,
                _vml_text(body),
                _client_fields(body),
                m[1].decode(),
            )
        )
    return Vml(part, data, tuple(shapes))


# VML text and client fields -----------------------------------------------------------------------

# Every pattern stops at the next "<" or is bounded, so the scan is linear in the part's size.
_TEXTBOX_START = re.compile(rb"<(?:[\w.-]{1,40}:)?textbox\b[^<>]{0,4096}>")
_TEXTBOX_END = re.compile(rb"</(?:[\w.-]{1,40}:)?textbox\s*>")
_TAG = re.compile(rb"<(/?)([A-Za-z][\w.-]{0,40})\b([^<>]{0,4096})>|([^<]+)")
_MARKUP_BREAK = re.compile(r"[ \t]*\r?\n[ \t\r\n]*")
_RUN_ATTR = re.compile(rb"""([\w:.-]{1,80})\s*=\s*(?:"([^"]{0,4096})"|'([^']{0,4096})')""")


@dataclass(frozen=True, slots=True)
class VmlTextRun:
    """A run of a VML shape's text box (``v:textbox``): a control's caption, a note's text.

    Read by bounded regular expressions from the box's ``div`` and ``font`` markup, as stored.

    Attributes:
        text: Its text, entities decoded.
        paragraph: The paragraph it is in, 0-based: each ``div`` or ``p``, and each ``br``,
            starts one.
        face: The ``font`` element's ``face``, or ``None``.
        size: The ``font`` element's ``size`` in points (stored in twentieths), or ``None``.
        color: The ``font`` element's ``color`` as stored (``#FF0000``), or ``None``.
        bold: Inside ``b``.
        italic: Inside ``i``.
        underline: Inside ``u``.
    """

    text: str
    paragraph: int
    face: str | None = None
    size: float | None = None
    color: str | None = None
    bold: bool = False
    italic: bool = False
    underline: bool = False


def _run_attrs(text: bytes) -> dict[str, str]:
    return {
        m[1].decode(): html.unescape((m[2] if m[2] is not None else m[3] or b"").decode())
        for m in _RUN_ATTR.finditer(text)
    }


def _vml_text(body: bytes) -> tuple[VmlTextRun, ...]:
    """The runs of a VML shape's text box (``v:textbox``), by bounded regular expressions.

    ``div`` and ``p`` start a paragraph, as ``br`` does; ``font``, ``b``, ``i`` and ``u`` set a
    run's face, size, color and weight.
    """
    start = _TEXTBOX_START.search(body)
    if start is None:
        return ()
    end = _TEXTBOX_END.search(body, start.end())
    region = body[start.end() : end.start() if end is not None else len(body)]
    fonts: list[dict[str, str]] = []
    bold = italic = underline = 0
    paragraph = -1
    runs: list[VmlTextRun] = []
    for m in _TAG.finditer(region):
        if m[4] is not None:
            # A line break in the markup, with the indent after it, is one space: Excel wraps
            # a caption's line so when it saves, and reads it back unchanged (fixture
            # controls: "A label" saved as "A", a line break, an indent and "label").
            raw = html.unescape(m[4].decode("utf-8", "replace"))
            if not raw.strip() and "\n" in raw:  # the markup's own indent between tags
                continue
            text = _MARKUP_BREAK.sub(" ", raw)
            if not text.strip() and not runs:
                continue
            font = fonts[-1] if fonts else {}
            size = integer(font.get("size"))
            runs.append(
                VmlTextRun(
                    text, max(paragraph, 0), font.get("face"),
                    size / 20 if size is not None else None, font.get("color"),
                    bold > 0, italic > 0, underline > 0,
                )
            )  # fmt: skip
            continue
        closing, name = m[1] == b"/", m[2].decode().lower()
        if (name in ("div", "p") and not closing) or name == "br":
            paragraph += 1
        elif name == "font":
            if closing:
                if fonts:
                    fonts.pop()
            else:
                inherited = dict(fonts[-1]) if fonts else {}
                fonts.append(inherited | _run_attrs(m[3]))
        elif name == "b":
            bold += -1 if closing else 1
        elif name == "i":
            italic += -1 if closing else 1
        elif name == "u":
            underline += -1 if closing else 1
    return tuple(r for r in runs if r.text.strip() or r.text == " ")


def _client_fields(body: bytes) -> tuple[tuple[str, str], ...]:
    """Every child of a VML shape's ``x:ClientData``, in order, repeated names kept."""
    client = _CLIENT.search(body)
    if client is None or client[1].rstrip().endswith(b"/"):
        return ()
    close = _CLIENT_END.search(body, client.end())
    region = body[client.end() : close.start() if close is not None else len(body)]
    return tuple(
        (f[1].decode(), (f[3] or b"").decode("utf-8", "replace"))
        for f in _CLIENT_FIELD.finditer(region)
    )


# Text bodies (``xdr:txBody``) -------------------------------------------------------------------

_POINT = 100  # sizes and spacing in points are stored in hundredths


@dataclass(frozen=True, slots=True)
class TextRunProperties:
    """A run's character properties (``a:rPr``, ``a:defRPr``, ``a:endParaRPr``).

    Attributes:
        latin: The Latin typeface as stored (``Arial``, or a theme font such as ``+mn-lt``),
            or ``None``.
        east_asian: The East Asian typeface (``a:ea``), or ``None``.
        complex: The complex-script typeface (``a:cs``), or ``None``.
        size: The size in points (``sz``, stored in hundredths), or ``None``.
        bold: ``b``, or ``None`` when absent.
        italic: ``i``, or ``None`` when absent.
        underline: ``u`` as stored (``sng``, ``dbl``, ``none``, ...), or ``None``.
        strike: ``strike`` as stored (``sngStrike``, ``dblStrike``, ``noStrike``), or ``None``.
        baseline: The baseline shift as a fraction of the size (``baseline``; 0.3 for a
            superscript), or ``None``.
        fill: The text's fill (a solid fill's color, or a gradient), or ``None``.
        highlight: The highlight color (``a:highlight``), or ``None``.
        source: The element.
    """

    latin: str | None = None
    east_asian: str | None = None
    complex: str | None = None
    size: float | None = None
    bold: bool | None = None
    italic: bool | None = None
    underline: str | None = None
    strike: str | None = None
    baseline: float | None = None
    fill: DrawingFill | None = None
    highlight: DrawingColor | None = None
    source: ET.Element | None = field(default=None, compare=False, repr=False)


@dataclass(frozen=True, slots=True)
class TextSpacing:
    """Line or paragraph spacing (``a:lnSpc``, ``a:spcBef``, ``a:spcAft``): one of the two.

    Attributes:
        percent: As a fraction of a line (``a:spcPct``; 1.5 for one and a half), or ``None``.
        points: In points (``a:spcPts``, stored in hundredths), or ``None``.
    """

    percent: float | None = None
    points: float | None = None


@dataclass(frozen=True, slots=True)
class TextParagraphProperties:
    """A paragraph's properties (``a:pPr``, or a list style's ``a:lvlNpPr``).

    Attributes:
        alignment: ``algn`` as stored (``l``, ``ctr``, ``r``, ``just``, ``dist``), or ``None``.
        level: ``lvl`` (0-based), or ``None``.
        margin_left: The left margin in EMU (``marL``), or ``None``.
        indent: The first line's indent in EMU (``indent``, negative for a hanging one), or
            ``None``.
        line_spacing: ``a:lnSpc``, or ``None``.
        space_before: ``a:spcBef``, or ``None``.
        space_after: ``a:spcAft``, or ``None``.
        bullet: The bullet's element (``buNone``, ``buAutoNum``, ``buChar``, ``buBlip``), or
            ``None``; its details stay in ``source``.
        defaults: The default run properties (``a:defRPr``), or ``None``.
        source: The element.
    """

    alignment: str | None = None
    level: int | None = None
    margin_left: int | None = None
    indent: int | None = None
    line_spacing: TextSpacing | None = None
    space_before: TextSpacing | None = None
    space_after: TextSpacing | None = None
    bullet: str | None = None
    defaults: TextRunProperties | None = None
    source: ET.Element | None = field(default=None, compare=False, repr=False)


@dataclass(frozen=True, slots=True)
class TextRun:
    """A run, a line break or a field of a paragraph.

    Attributes:
        kind: The element: ``r`` (a run), ``br`` (a line break) or ``fld`` (a field, such as
            the text of a cell a shape is linked to).
        text: Its text (``a:t``); ``""`` for a line break.
        properties: Its run properties (``a:rPr``), or ``None``.
        field_type: A field's ``type`` as stored (``TxLink``, ...), else ``None``.
    """

    kind: Literal["r", "br", "fld"]
    text: str = ""
    properties: TextRunProperties | None = None
    field_type: str | None = None


@dataclass(frozen=True, slots=True)
class TextParagraph:
    """A paragraph (``a:p``).

    Attributes:
        properties: Its properties (``a:pPr``), or ``None``.
        runs: Its runs, line breaks and fields in file order.
        end: The end-of-paragraph run properties (``a:endParaRPr``), which size an empty
            paragraph, or ``None``.
    """

    properties: TextParagraphProperties | None = None
    runs: tuple[TextRun, ...] = ()
    end: TextRunProperties | None = None


@dataclass(frozen=True, slots=True)
class TextBody:
    """A shape's text (``xdr:txBody``): its box settings, list style and paragraphs.

    Text in drawings; a cell's rich text is :class:`RichString`, with :class:`Run`.

    Attributes:
        insets: Left, top, right and bottom insets in EMU (``lIns``, ``tIns``, ``rIns``,
            ``bIns``), each ``None`` when absent.
        anchor: ``anchor`` as stored (``t``, ``ctr``, ``b``, ``just``, ``dist``), or ``None``.
        anchor_center: ``anchorCtr``, or ``None`` when absent.
        wrap: ``wrap`` as stored (``square``, ``none``), or ``None``.
        vertical: ``vert`` as stored (``horz``, ``vert``, ``vert270``, ``eaVert``, ...), or
            ``None``.
        rotation: ``rot`` in degrees, or ``None``.
        upright: ``upright``, or ``None`` when absent.
        vertical_overflow: ``vertOverflow`` as stored (``overflow``, ``clip``, ``ellipsis``),
            or ``None``.
        horizontal_overflow: ``horzOverflow`` as stored (``overflow``, ``clip``), or ``None``.
        autofit: The autofit's element (``noAutofit``, ``spAutoFit``, ``normAutofit``), or
            ``None``.
        font_scale: ``normAutofit``'s ``fontScale`` as a fraction, or ``None``.
        line_spacing_reduction: ``normAutofit``'s ``lnSpcReduction`` as a fraction, or ``None``.
        columns: ``numCol``, or ``None``.
        column_spacing: ``spcCol`` in EMU, or ``None``.
        levels: The list style's levels (``a:lstStyle``), each its number (1 to 9) and its
            properties, in file order.
        paragraphs: The paragraphs in file order.
        source: The ``xdr:txBody`` element.
    """

    insets: tuple[int | None, int | None, int | None, int | None] = (None, None, None, None)
    anchor: str | None = None
    anchor_center: bool | None = None
    wrap: str | None = None
    vertical: str | None = None
    rotation: float | None = None
    upright: bool | None = None
    vertical_overflow: str | None = None
    horizontal_overflow: str | None = None
    autofit: str | None = None
    font_scale: float | None = None
    line_spacing_reduction: float | None = None
    columns: int | None = None
    column_spacing: int | None = None
    levels: tuple[tuple[int, TextParagraphProperties], ...] = ()
    paragraphs: tuple[TextParagraph, ...] = ()
    source: ET.Element | None = field(default=None, compare=False, repr=False)


_BULLETS = ("buNone", "buAutoNum", "buChar", "buBlip")
_AUTOFITS = ("noAutofit", "spAutoFit", "normAutofit")
_RUNS = ("r", "br", "fld")


def _points(element: ET.Element | None, name: str) -> float | None:
    value = integer(element.get(name)) if element is not None else None
    return value / _POINT if value is not None else None


def _run_props(element: ET.Element | None) -> TextRunProperties | None:
    if element is None:
        return None
    faces = [_first(element, n) for n in ("latin", "ea", "cs")]
    latin, east_asian, complex_ = (f.get("typeface") if f is not None else None for f in faces)
    highlight = _first(element, "highlight")
    return TextRunProperties(
        latin,
        east_asian,
        complex_,
        _points(element, "sz"),
        _optional_flag(element, "b"),
        _optional_flag(element, "i"),
        element.get("u"),
        element.get("strike"),
        _fraction(element, "baseline"),
        _fill(element),
        _color(highlight),
        element,
    )


def _spacing(element: ET.Element | None) -> TextSpacing | None:
    if element is None:
        return None
    pct, pts = _first(element, "spcPct"), _first(element, "spcPts")
    return TextSpacing(
        _fraction(pct, "val") if pct is not None else None,
        _points(pts, "val"),
    )


def _paragraph_props(element: ET.Element | None) -> TextParagraphProperties | None:
    if element is None:
        return None
    return TextParagraphProperties(
        element.get("algn"),
        integer(element.get("lvl")),
        integer(element.get("marL")),
        integer(element.get("indent")),
        _spacing(_first(element, "lnSpc")),
        _spacing(_first(element, "spcBef")),
        _spacing(_first(element, "spcAft")),
        next((local(c.tag) for c in element if local(c.tag) in _BULLETS), None),
        _run_props(_first(element, "defRPr")),
        element,
    )


def _paragraph(p: ET.Element) -> TextParagraph:
    runs = []
    for child in p:
        kind = local(child.tag)
        if kind not in _RUNS:
            continue
        text = _first(child, "t")
        runs.append(
            TextRun(
                cast(Literal["r", "br", "fld"], kind),
                (text.text or "") if text is not None else "",
                _run_props(_first(child, "rPr")),
                child.get("type") if kind == "fld" else None,
            )
        )
    return TextParagraph(
        _paragraph_props(_first(p, "pPr")), tuple(runs), _run_props(_first(p, "endParaRPr"))
    )


def _text_body(body: ET.Element) -> TextBody:
    pr = _first(body, "bodyPr")
    if pr is None:
        pr = ET.Element("bodyPr")
    fit = next((c for c in pr if local(c.tag) in _AUTOFITS), None)
    listed = _first(body, "lstStyle")
    levels = []
    for child in listed if listed is not None else ():
        name = local(child.tag)
        if name.startswith("lvl") and name.endswith("pPr") and name[3:-3].isdigit():
            props = _paragraph_props(child)
            if props is not None:
                levels.append((int(name[3:-3]), props))
    return TextBody(
        (integer(pr.get("lIns")), integer(pr.get("tIns")),
         integer(pr.get("rIns")), integer(pr.get("bIns"))),
        pr.get("anchor"),
        _optional_flag(pr, "anchorCtr"),
        pr.get("wrap"),
        pr.get("vert"),
        _degrees(pr, "rot"),
        _optional_flag(pr, "upright"),
        pr.get("vertOverflow"),
        pr.get("horzOverflow"),
        local(fit.tag) if fit is not None else None,
        _fraction(fit, "fontScale") if fit is not None else None,
        _fraction(fit, "lnSpcReduction") if fit is not None else None,
        integer(pr.get("numCol")),
        integer(pr.get("spcCol")),
        tuple(levels),
        tuple(_paragraph(p) for p in body if local(p.tag) == "p"),
        body,
    )  # fmt: skip


# Theme style references (``xdr:style``) and effect styles -------------------------------------


@dataclass(frozen=True, slots=True)
class StyleReference:
    """A shape's reference into the theme's format scheme (``a:lnRef``, ``a:fillRef``, ...).

    Attributes:
        index: ``idx``: 1-based into the scheme's list (for a fill, 1001 and up into its
            background fills), 0 for none; ``None`` when absent or not an integer. Applying it
            is the consumer's.
        color: The color that takes the place of the style's ``phClr``, or ``None``.
    """

    index: int | None
    color: DrawingColor | None


@dataclass(frozen=True, slots=True)
class FontReference:
    """A shape's reference to the theme's fonts (``a:fontRef``).

    Attributes:
        index: ``idx`` as stored: ``major``, ``minor`` or ``none``, or ``None`` when absent.
        color: The text's color, or ``None``.
    """

    index: str | None
    color: DrawingColor | None


@dataclass(frozen=True, slots=True)
class ShapeStyle:
    """A shape's theme style reference (``xdr:style``).

    Attributes:
        line: The outline's reference (``a:lnRef``), or ``None``.
        fill: The fill's reference (``a:fillRef``), or ``None``.
        effect: The effects' reference (``a:effectRef``), or ``None``.
        font: The text's font reference (``a:fontRef``), or ``None``.
        source: The ``xdr:style`` element.
    """

    line: StyleReference | None = None
    fill: StyleReference | None = None
    effect: StyleReference | None = None
    font: FontReference | None = None
    source: ET.Element | None = field(default=None, compare=False, repr=False)


def _shape_style(style: ET.Element) -> ShapeStyle:
    def ref(name: str) -> StyleReference | None:
        found = _first(style, name)
        return (
            StyleReference(integer(found.get("idx")), _color(found)) if found is not None else None
        )

    font = _first(style, "fontRef")
    return ShapeStyle(
        ref("lnRef"),
        ref("fillRef"),
        ref("effectRef"),
        FontReference(font.get("idx"), _color(font)) if font is not None else None,
        style,
    )


@dataclass(frozen=True, slots=True)
class EffectStyle:
    """One of the theme's effect styles (``a:effectStyle``).

    Attributes:
        effects: Its effects by element name in file order, each once (``outerShdw``, ...).
        shadow: Its first outer shadow, or ``None``.
        source: The element, with its 3-D scene and shape settings (``a:scene3d``, ``a:sp3d``).
    """

    effects: tuple[str, ...] = ()
    shadow: DrawingShadow | None = None
    source: ET.Element | None = field(default=None, compare=False, repr=False)


def _effects_of(element: ET.Element) -> tuple[tuple[str, ...], DrawingShadow | None]:
    """The effects an element lists (``a:effectLst``, ``a:effectDag``), and its first shadow."""
    effects: list[str] = []
    shadow = None
    for name in ("effectLst", "effectDag"):
        found = _first(element, name)
        for effect in found if found is not None else ():
            effects.append(local(effect.tag))
            if local(effect.tag) == "outerShdw" and shadow is None:
                shadow = _shadow(effect)
    return tuple(dict.fromkeys(e for e in effects if e != "extLst")), shadow


def _effect_style(element: ET.Element) -> EffectStyle:
    effects, shadow = _effects_of(element)
    return EffectStyle(effects, shadow, element)
