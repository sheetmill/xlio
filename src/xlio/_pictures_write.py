"""Pictures added to a sheet, as Excel writes them, and an image's size read from its bytes.

Behind ``xlio.edit.Sheet.add_picture``. What Excel writes for a picture it inserts, by its Insert >
Picture dialog and by its object model, alike on both platforms but for the size and place, which
are the caller's (captures ``picture_add`` and ``picture_types``, Excel for Mac, and
``tests/captures/windows/picture_add.tsv``, Excel for Windows):

- the sheet's ``<drawing r:id>`` and its relationship to ``xl/drawings/drawingN.xml``
  (``drawing+xml``), made where the sheet has none; a ``Default`` content type per image extension;
- in the drawing part (root ``xdr:wsDr`` declaring ``xdr`` and ``a``), per picture the anchor the
  caller gives (Excel's dialog writes ``twoCellAnchor editAs="oneCell"``), then ``xdr:pic``: ``cNvPr
  id`` and ``name="Picture N"`` (the first picture id 3 and "Picture 2", the second id 5 and
  "Picture 4"; beside a text box of id 2, id 4 and "Picture 3": the id two past the drawing's
  highest, the name's number one less; each sheet's drawing from id 3), ``descr`` where given, an
  ``a16:creationId`` (a random GUID); ``a:picLocks``, ``noChangeAspect="1"`` as the dialog writes it
  (bare as Excel for Mac's scripting writes it; Windows' ``Shapes.AddPicture2`` locks it); ``a:blip
  r:embed`` with ``a14:useLocalDpi val="0"`` (bare for an EMF or WMF), ``a:stretch/a:fillRect``;
  ``a:xfrm`` (offset and size, beside the anchor), ``a:prstGeom prst="rect"``; ``xdr:clientData``;
- the image once in ``xl/media/imageN.ext``, kept as it is: one part for the same bytes twice, on
  one sheet or two.

Types taken: PNG, GIF, JPEG (``.jpg``), TIFF, EMF and WMF, which Excel keeps as they are (EMF and
WMF: capture ``picture_types``). BMP and WebP are refused (Excel stores them as PNG, which xlio
cannot make); SVG is not built.
"""

from __future__ import annotations

import math
import struct
from collections.abc import Callable, Sequence
from dataclasses import dataclass

from xlio import _fresh
from xlio._drawing import Anchor, Marker
from xlio._edit import PackageEdit
from xlio._markup import Element, fitted, parse

__all__ = ["DrawingBox", "PictureStep", "image_size", "image_type", "prepare"]

XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
DRAWING = REL + "/drawing"
IMAGE = REL + "/image"
CHART = REL + "/chart"
DRAWING_TYPE = "application/vnd.openxmlformats-officedocument.drawing+xml"
DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
# The worksheet's children after drawing (ECMA-376 Part 1, 18.3.1.99).
AFTER = ("legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls",
         "webPublishItems", "tableParts", "extLst")  # fmt: skip
TYPES = {"png": ("png", "image/png"), "gif": ("gif", "image/gif"),
         "jpeg": ("jpg", "image/jpeg"), "tiff": ("tiff", "image/tiff"),
         "emf": ("emf", "image/x-emf"), "wmf": ("wmf", "image/x-wmf")}  # fmt: skip


Size = tuple[int, int, float | None, float | None]


@dataclass(frozen=True)
class DrawingBox:
    """Where a picture, a slicer or a timeline is, as the caller measures it, in EMUs.

    Excel writes both forms of the place: the anchor and the picture's own ``a:xfrm``. xlio
    computes neither: they depend on the columns' widths and the rows' heights on the edit's
    platform, and the picture's size on its pixels and resolution (:func:`image_size`). Excel's
    Insert > Picture dialog anchors a picture with two cells, ``edit_as="oneCell"`` (capture
    ``picture_add``).

    Attributes:
        anchor: The anchor, the reader's type: ``"twoCell"`` with ``from_``, ``to`` and
            optionally ``edit_as``; ``"oneCell"`` with ``from_`` and ``ext``; ``"absolute"`` with
            ``pos`` and ``ext``. Markers 0-based, offsets in EMUs.
        left: The picture's left edge, in EMUs from the sheet's left (``a:off x``).
        top: Its top edge, in EMUs from the sheet's top (``a:off y``).
        width: Its width in EMUs (``a:ext cx``).
        height: Its height in EMUs (``a:ext cy``).
    """

    anchor: Anchor
    left: int
    top: int
    width: int
    height: int

    def __post_init__(self) -> None:
        numbers = (self.left, self.top, self.width, self.height)
        if any(type(n) is not int or n < 0 for n in numbers):
            raise ValueError("a picture box's position and size are whole EMUs, none negative")
        a = self.anchor
        need = {"twoCell": a.from_ is not None and a.to is not None,
                "oneCell": a.from_ is not None and a.ext is not None,
                "absolute": a.pos is not None and a.ext is not None}  # fmt: skip
        if not need.get(a.kind, False):
            raise ValueError(f"a {a.kind} anchor without its places")
        for marker in (a.from_, a.to):
            if marker is not None and any(
                type(n) is not int or n < 0
                for n in (marker.column, marker.column_offset, marker.row, marker.row_offset)
            ):
                raise ValueError("an anchor's cells and offsets are whole numbers, none negative")


@dataclass(frozen=True)
class PictureStep:
    """A picture: its bytes and type, where, its id and name, alt text, aspect lock."""

    image: bytes
    kind: str
    box: DrawingBox
    id: int
    name: str
    description: str | None
    lock_aspect: bool
    cstate: str | None = None


@dataclass(frozen=True)
class ShapeStep:
    """Another shape: where, its id, and its content, given a new creation id."""

    box: DrawingBox
    id: int
    xml: Callable[[str], str]


def image_type(image: bytes) -> str:
    """``png``, ``gif``, ``jpeg``, ``tiff``, ``emf`` or ``wmf`` from an image's first bytes.

    The types :meth:`Sheet.add_picture` takes, as their signatures give them (not the file's
    extension).

    Raises:
        ValueError: Another type: BMP and WebP (Excel stores them as PNG), SVG (not built) and the
            rest.
    """
    if image.startswith(b"\x89PNG\r\n\x1a\n"):
        return "png"
    if image[:6] in (b"GIF87a", b"GIF89a"):
        return "gif"
    if image.startswith(b"\xff\xd8\xff"):
        return "jpeg"
    if image[:4] in (b"II*\x00", b"MM\x00*"):
        return "tiff"
    if image[:4] == b"\x01\x00\x00\x00" and image[40:44] == b" EMF":
        return "emf"
    if image[:4] == b"\xd7\xcd\xc6\x9a" or (
        image[:2] in (b"\x01\x00", b"\x02\x00") and image[2:4] == b"\x09\x00"
    ):
        return "wmf"
    if image.startswith(b"BM"):
        raise ValueError("a BMP picture: Excel stores it as PNG; give it as PNG")
    if image[:4] == b"RIFF" and image[8:12] == b"WEBP":
        raise ValueError("a WebP picture: Excel stores it as PNG; give it as PNG")
    raise ValueError("not a picture xlio writes (PNG, GIF, JPEG, TIFF, EMF or WMF)")


def _png_size(image: bytes) -> Size:
    width, height = struct.unpack(">II", image[16:24])
    dpi: tuple[float | None, float | None] = (None, None)
    at = 8
    while at + 8 <= len(image):
        length, kind = struct.unpack(">I4s", image[at : at + 8])
        if kind == b"pHYs" and length == 9:
            x, y, unit = struct.unpack(">IIB", image[at + 8 : at + 17])
            if unit == 1:
                dpi = (x * 0.0254, y * 0.0254)
            break
        if kind in (b"IDAT", b"IEND"):
            break
        at += 12 + length
    return width, height, dpi[0], dpi[1]


def _jpeg_size(image: bytes) -> Size:
    dpi: tuple[float | None, float | None] = (None, None)
    exif = False
    at = 2
    while at + 4 <= len(image):
        if image[at] != 0xFF:
            at += 1
            continue
        marker = image[at + 1]
        if marker in (0xD8, 0x01) or 0xD0 <= marker <= 0xD7:
            at += 2
            continue
        (length,) = struct.unpack(">H", image[at + 2 : at + 4])
        body = image[at + 4 : at + 2 + length]
        if marker == 0xE0 and body.startswith(b"JFIF\x00") and len(body) >= 12 and not exif:
            unit, x, y = struct.unpack(">BHH", body[7:12])
            if unit == 1:
                dpi = (float(x), float(y))
            elif unit == 2:
                dpi = (x * 2.54, y * 2.54)
        if marker == 0xE1 and body.startswith(b"Exif\x00\x00") and len(body) > 14:
            # EXIF's resolution comes before JFIF's density (capture picture_dpi, both platforms)
            _, _, x_res, y_res = _tiff_size(body[6:])
            if x_res and y_res:
                dpi, exif = (x_res, y_res), True
        if marker in (0xC0, 0xC1, 0xC2, 0xC3, 0xC5, 0xC6, 0xC7, 0xC9, 0xCA, 0xCB, 0xCD, 0xCE, 0xCF):
            height, width = struct.unpack(">HH", body[1:5])
            return width, height, dpi[0], dpi[1]
        at += 2 + length
    raise ValueError("a JPEG without a frame header")


def _tiff_size(image: bytes) -> Size:
    end = "<" if image[:2] == b"II" else ">"
    (first,) = struct.unpack(end + "I", image[4:8])
    (count,) = struct.unpack(end + "H", image[first : first + 2])
    tags: dict[int, float] = {}
    for k in range(count):
        at = first + 2 + 12 * k
        tag, kind, _, value = struct.unpack(end + "HHI4s", image[at : at + 12])
        if kind == 3:
            tags[tag] = struct.unpack(end + "H", value[:2])[0]
        elif kind == 4:
            tags[tag] = struct.unpack(end + "I", value)[0]
        elif kind == 5:
            (where,) = struct.unpack(end + "I", value)
            num, den = struct.unpack(end + "II", image[where : where + 8])
            tags[tag] = num / den if den else 0.0
    unit = tags.get(296, 2)
    scale = 1.0 if unit == 2 else 2.54 if unit == 3 else None

    def dpi(tag: int) -> float | None:
        value = tags.get(tag)
        return value * scale if value and scale is not None else None

    return int(tags.get(256, 0)), int(tags.get(257, 0)), dpi(282), dpi(283)


def _emf_size(image: bytes) -> Size:
    """The frame in its reference device's pixels, rounded up, as Excel sizes an EMF.

    The frame (``rclFrame``, 0.01 mm) times the device's pixels a millimeter (``szlDevice``
    over ``szlMillimeters``), on both platforms (captures ``picture_routes`` and
    ``tests/captures/windows/picture_add.tsv``); no resolution: Excel for Windows draws those
    pixels at 96 dpi, Excel for Mac's dialog at 72. Without a device size, the bounds.
    """
    left, top, right, bottom = struct.unpack("<4i", image[8:24])
    f_left, f_top, f_right, f_bottom = struct.unpack("<4i", image[24:40])
    dx, dy, mx, my = struct.unpack("<4i", image[72:88])
    if dx <= 0 or dy <= 0 or mx <= 0 or my <= 0:
        return right - left + 1, bottom - top + 1, None, None
    width = math.ceil((f_right - f_left) / 100 * dx / mx - 1e-9)
    height = math.ceil((f_bottom - f_top) / 100 * dy / my - 1e-9)
    return width, height, None, None


def _wmf_size(image: bytes) -> Size:
    """A placeable WMF's bounds in its units, and its units an inch."""
    if image[:4] != b"\xd7\xcd\xc6\x9a":
        raise ValueError("a WMF without a placeable header gives no size")
    left, top, right, bottom, inch = struct.unpack("<hhhhH", image[6:16])
    return abs(right - left), abs(bottom - top), float(inch) or None, float(inch) or None


def image_size(image: bytes) -> Size:
    """An image's width and height in pixels and its resolution across and down, in dpi.

    Read from a PNG's ``IHDR`` and ``pHYs``, a GIF's screen descriptor, a JPEG's frame header and
    its EXIF resolution, else its ``JFIF`` density (as Excel takes them on both platforms: capture
    ``picture_dpi``), a TIFF's first directory; an EMF's frame in its reference device's pixels,
    rounded up, without a resolution (as Excel sizes one: Windows draws them at 96 dpi, the Mac's
    dialog at 72); a placeable WMF's bounds in its own units and those units an inch. A
    resolution the image does not give is ``None``.

    Raises:
        ValueError: Not a PNG, GIF, JPEG, TIFF, EMF or WMF, one whose header is cut short, or a
            WMF without a placeable header (which gives no size).
    """
    kind = image_type(image)
    try:
        if kind == "png":
            return _png_size(image)
        if kind == "gif":
            width, height = struct.unpack("<HH", image[6:10])
            return width, height, None, None
        if kind == "jpeg":
            return _jpeg_size(image)
        if kind == "emf":
            return _emf_size(image)
        if kind == "wmf":
            return _wmf_size(image)
        return _tiff_size(image)
    except struct.error as error:
        raise ValueError(f"a {kind} image cut short") from error


@dataclass(frozen=True)
class ChartStep:
    """A chart's frame: where, its id, name and alt text, and the chart part it shows."""

    box: DrawingBox
    id: int
    name: str
    description: str | None
    part: str


# The drawing part ------------------------------------------------------------------------------


def _uid() -> str:
    return _fresh.guid()


def _attr_esc(text: str) -> str:
    return (
        text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")
    )


def _marker(name: str, m: Marker) -> str:
    col = f"<xdr:col>{m.column}</xdr:col><xdr:colOff>{m.column_offset}</xdr:colOff>"
    row = f"<xdr:row>{m.row}</xdr:row><xdr:rowOff>{m.row_offset}</xdr:rowOff>"
    return f"<xdr:{name}>{col}{row}</xdr:{name}>"


def _blip(kind: str, rid: str, cstate: str | None = None) -> str:
    """The blip: a raster image's with ``a14:useLocalDpi``, a metafile's bare.

    Captures ``picture_types``; a compression mark goes after the relationship (``picture_dpi``).
    """
    mark = f' cstate="{cstate}"' if cstate else ""
    if kind in ("emf", "wmf"):
        return f'<a:blip xmlns:r="{REL}" r:embed="{rid}"{mark}/>'
    return (f'<a:blip xmlns:r="{REL}" r:embed="{rid}"{mark}><a:extLst>'
            '<a:ext uri="{28A0092B-C50C-407E-A947-70E740481C1C}"><a14:useLocalDpi '
            'xmlns:a14="http://schemas.microsoft.com/office/drawing/2010/main" val="0"/></a:ext>'
            "</a:extLst></a:blip>")  # fmt: skip


def anchor_xml(step: PictureStep, rid: str) -> str:
    """The anchor element Excel writes for ``step``'s picture, its image related as ``rid``."""
    b = step.box
    descr = f' descr="{_attr_esc(step.description)}"' if step.description is not None else ""
    locks = '<a:picLocks noChangeAspect="1"/>' if step.lock_aspect else "<a:picLocks/>"
    pic = (
        f'<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{step.id}" name="{_attr_esc(step.name)}"{descr}>'
        '<a:extLst><a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}">'
        '<a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" '
        f'id="{_uid()}"/></a:ext></a:extLst></xdr:cNvPr><xdr:cNvPicPr>{locks}</xdr:cNvPicPr>'
        f"</xdr:nvPicPr><xdr:blipFill>{_blip(step.kind, rid, step.cstate)}"
        "<a:stretch><a:fillRect/></a:stretch>"
        "</xdr:blipFill><xdr:spPr>"
        f'<a:xfrm><a:off x="{b.left}" y="{b.top}"/><a:ext cx="{b.width}" cy="{b.height}"/>'
        '</a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>'
        "<xdr:clientData/>"
    )
    return anchored(b, pic)


def chart_sheet_drawing(step: ChartStep, rid: str) -> bytes:
    """A chart sheet's drawing part: the one frame, which Excel locks from being grouped.

    As Excel writes a chart moved to a new sheet (capture ``chart_features``, case
    ``chart_sheet``, both platforms).
    """
    locked = '<xdr:cNvGraphicFramePr><a:graphicFrameLocks noGrp="1"/></xdr:cNvGraphicFramePr>'
    frame = chart_anchor_xml(step, rid).replace("<xdr:cNvGraphicFramePr/>", locked, 1)
    return f'{DECLARATION}<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}">{frame}</xdr:wsDr>'.encode()


def chart_anchor_xml(step: ChartStep, rid: str) -> str:
    """The anchor Excel writes for a chart's frame, its chart part related as ``rid``.

    As Excel saves a chart it inserts (``tests/files/excel/drawings.xlsx``): a ``graphicFrame``
    with an empty ``macro``, its own transform at zero, and the chart named by relationship.
    """
    descr = f' descr="{_attr_esc(step.description)}"' if step.description is not None else ""
    frame = (
        f'<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="{step.id}" '
        f'name="{_attr_esc(step.name)}"{descr}><a:extLst>'
        '<a:ext uri="{FF2B5EF4-FFF2-40B4-BE49-F238E27FC236}">'
        '<a16:creationId xmlns:a16="http://schemas.microsoft.com/office/drawing/2014/main" '
        f'id="{_uid()}"/></a:ext></a:extLst></xdr:cNvPr><xdr:cNvGraphicFramePr/>'
        '</xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
        '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
        f'xmlns:r="{REL}" r:id="{rid}"/></a:graphicData></a:graphic></xdr:graphicFrame>'
        "<xdr:clientData/>"
    )
    return anchored(step.box, frame)


def remove_charts(
    edit: PackageEdit, sheet: str, parts: Sequence[str]
) -> tuple[
    dict[str, Callable[[bytes, bytes], bytes | None]],
    dict[str, tuple[Sequence[str], Callable[[bytes], bytes]]],
]:
    """Take the frame showing ``parts`` (one chart, or its two forms) off sheet ``sheet``.

    The chart parts go with it, and what they alone are related to (style, colors, user shapes);
    so does the drawing part once nothing is left in it. Returns the sheet's hooks and inserts.

    Raises:
        ValueError: A chart in a group of shapes, or a drawing not as Excel writes it.
    """
    drawing = drawing_of(edit, sheet)
    if drawing is None:
        raise ValueError("the sheet has no drawing")
    ids = {r.encode() for r, _, t, ext in edit.relationships(drawing) if t in parts and not ext}
    text = edit.read(drawing)
    kinds = ("twoCellAnchor", "oneCellAnchor", "absoluteAnchor")
    anchors = list(parse(text, drawing).find(XDR, *kinds))
    mine = [a for a in anchors if any(e.value("id", REL) in ids for e in a.walk())]
    if len(mine) != 1:
        raise ValueError("the chart is not in one place of the sheet's drawing")
    if next(mine[0].find(XDR, "grpSp"), None) is not None:
        raise ValueError("a chart in a group of shapes")
    for part in parts:
        _remove_with_own(edit, part)
    if len(anchors) > 1:
        edit.set(drawing, text[: mine[0].start] + text[mine[0].end :])
        return {}, {}
    edit.remove(drawing)
    return {"drawing": lambda _, __: b""}, {}


def _remove_with_own(edit: PackageEdit, part: str) -> None:
    """Remove a part and the parts it alone is related to."""
    own = [t for _, _, t, ext in edit.relationships(part) if not ext and edit.exists(t)]
    edit.remove(part)
    rels = [n for n in edit._names() if n.endswith(".rels")]
    for target in own:
        name = target.rpartition("/")[2].encode()
        if not any(name in edit.read(n) for n in rels if edit.exists(n)):
            edit.remove(target)


def anchored(box: DrawingBox, pic: str) -> str:
    """The anchor of a shape's box around its content."""
    a = box.anchor
    if a.kind == "twoCell":
        assert a.from_ is not None
        assert a.to is not None
        edit_as = f' editAs="{a.edit_as}"' if a.edit_as is not None else ""
        return (f"<xdr:twoCellAnchor{edit_as}>{_marker('from', a.from_)}{_marker('to', a.to)}"
                f"{pic}</xdr:twoCellAnchor>")  # fmt: skip
    assert a.ext is not None
    ext = f'<xdr:ext cx="{a.ext[0]}" cy="{a.ext[1]}"/>'
    if a.kind == "oneCell":
        assert a.from_ is not None
        return f"<xdr:oneCellAnchor>{_marker('from', a.from_)}{ext}{pic}</xdr:oneCellAnchor>"
    assert a.pos is not None
    pos = f'<xdr:pos x="{a.pos[0]}" y="{a.pos[1]}"/>'
    return f"<xdr:absoluteAnchor>{pos}{ext}{pic}</xdr:absoluteAnchor>"


def _new_drawing() -> bytes:
    return f'{DECLARATION}<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}"></xdr:wsDr>'.encode()


def drawing_of(edit: PackageEdit, part: str) -> str | None:
    """The sheet's drawing part, or ``None``."""
    return next((t for _, typ, t, ext in edit.relationships(part) if typ == DRAWING and not ext
                 and edit.exists(t)), None)  # fmt: skip


def inserted(text: bytes, root: Element, added: bytes) -> bytes:
    """A drawing part with ``added`` last in its root.

    Raises:
        ValueError: The part's root is not a sheet's drawing.
    """
    if root.uri != XDR or root.name != "wsDr":
        raise ValueError("the sheet's drawing part holds no drawing")
    if root.empty:  # <xdr:wsDr .../>
        tag = root.tag(root.name)
        return text[: root.head - 2] + b">" + added + b"</" + tag + b">" + text[root.head :]
    return text[: root.close] + added + text[root.close :]


def prepare(
    edit: PackageEdit, part: str, steps: Sequence[PictureStep | ShapeStep | ChartStep]
) -> tuple[
    dict[str, Callable[[bytes, bytes], bytes | None]],
    dict[str, tuple[Sequence[str], Callable[[bytes], bytes]]],
]:
    """Add ``steps``' pictures to the parts beside sheet ``part``; the sheet's hooks and inserts.

    Raises:
        ValueError: The sheet's drawing part is not one xlio can add to.
    """
    drawing = drawing_of(edit, part)
    rid = None
    if drawing is None:
        drawing = edit.free_name("xl/drawings/drawing{}.xml")
        edit.add(drawing, _new_drawing(), DRAWING_TYPE)
        rid = edit.relate(part, drawing, DRAWING)
    text = edit.read(drawing)
    root = parse(text, drawing)
    related = {t: r for r, typ, t, ext in edit.relationships(drawing) if typ == IMAGE and not ext}
    media = {n: edit.read(n) for n in edit._names() if n.startswith("xl/media/") and edit.exists(n)}
    added = []
    for step in steps:
        if isinstance(step, ShapeStep):
            added.append(anchored(step.box, step.xml(_uid())))
            continue
        if isinstance(step, ChartStep):
            added.append(chart_anchor_xml(step, edit.relate(drawing, step.part, CHART)))
            continue
        extension, content_type = TYPES[step.kind]
        target = next((n for n, data in media.items() if data == step.image), None)
        if target is None:
            target = edit.free_name(f"xl/media/image{{}}.{extension}")
            edit.ensure_default(extension, content_type)
            edit.add(target, step.image, None)
            media[target] = step.image
        if target not in related:
            related[target] = edit.relate(drawing, target, IMAGE)
        added.append(anchor_xml(step, related[target]))
    scope = {"xdr": XDR, "a": A}
    ours = (fitted(a.encode(), drawing, scope, root.scope) for a in added)
    edit.set(drawing, inserted(text, root, b"".join(ours)))
    if rid is None:
        return {}, {}
    made = rid

    def insert(prefix: bytes) -> bytes:
        return b"<" + prefix + b'drawing r:id="' + made.encode() + b'"/>'

    return {}, {"drawing": (AFTER, insert)}
