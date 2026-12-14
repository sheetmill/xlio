"""SmartArt: a diagram's graphic frame and the drawing Excel saves beside its data. Not yet public.

A diagram's frame (``a:graphicData`` holding ``dgm:relIds``) names four parts by the relationships
of the sheet's drawing part: data (``r:dm``), layout (``r:lo``), quick style (``r:qs``) and colors
(``r:cs``). Excel also saves the diagram drawn, as DrawingML shapes (``dsp:drawing``): the data
part's ``dsp:dataModelExt relId`` names it, again by a relationship of the sheet's drawing part.
Each saved shape's box is in EMU from the frame's top left, the frame being its anchor's box
(its own ``xdr:xfrm`` is written empty); placing it on the grid is the consumer's. A part that is
named but absent is listed in ``missing``; nothing is refused.
"""

from __future__ import annotations

import xml.etree.ElementTree as ET
from collections.abc import Callable, Mapping
from dataclasses import dataclass, field

from xlio._drawing import DrawingShape, _first, _rel_attr, _shape
from xlio._types import finite, flag, integer, local

DIAGRAM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
_PARTS = (("dm", "data"), ("lo", "layout"), ("qs", "style"), ("cs", "colors"))


@dataclass(frozen=True, slots=True)
class _DiagramShape:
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
class _Diagram:
    data_part: str | None = None
    layout_part: str | None = None
    style_part: str | None = None
    colors_part: str | None = None
    drawing_part: str | None = None
    shapes: tuple[_DiagramShape, ...] = ()
    missing: tuple[str, ...] = ()


def diagram_ids(frame: ET.Element) -> Mapping[str, str] | None:
    """A graphic frame's ``dgm:relIds``: ``dm``, ``lo``, ``qs``, ``cs`` to relationship ids."""
    graphic = _first(frame, "graphic")
    data = _first(graphic, "graphicData") if graphic is not None else None
    if data is None or data.get("uri") != DIAGRAM:
        return None
    ids = _first(data, "relIds")
    if ids is None:
        return None
    return {key: rid for key, _ in _PARTS if (rid := _rel_attr(ids, key)) is not None}


def _box(xfrm: ET.Element | None) -> tuple[int, int, int, int] | None:
    if xfrm is None:
        return None
    off, ext = _first(xfrm, "off"), _first(xfrm, "ext")
    if off is None or ext is None:
        return None
    values = [integer(off.get("x")), integer(off.get("y")), integer(ext.get("cx")),
              integer(ext.get("cy"))]  # fmt: skip
    return None if any(v is None for v in values) else tuple(values)  # type: ignore[return-value]


def _shapes(tree: ET.Element) -> list[_DiagramShape]:
    """The saved shapes, in z-order; a group's members are taken in its place, flattened."""
    out: list[_DiagramShape] = []
    stack = [iter(tree)]
    while stack:
        child = next(stack[-1], None)
        if child is None:
            stack.pop()
            continue
        name = local(child.tag)
        if name == "grpSp":
            stack.append(iter(child))
        elif name == "sp":
            nv = next((c for c in child if local(c.tag).startswith("nv")), None)
            props = _first(nv, "cNvPr") if nv is not None else None
            sp_pr = _first(child, "spPr")
            xfrm = _first(sp_pr, "xfrm") if sp_pr is not None else None
            get = xfrm.get if xfrm is not None else ET.Element("x").get
            out.append(
                _DiagramShape(
                    integer(props.get("id")) if props is not None else None,
                    props.get("name") if props is not None else None,
                    _box(xfrm),
                    _box(_first(child, "txXfrm")),
                    finite(get("rot"), 0.0) / 60_000,
                    flag(get("flipH"), False),
                    flag(get("flipV"), False),
                    _shape(child, props, {}),
                    child,
                )
            )
    return out


def read_diagram(
    ids: Mapping[str, str],
    rels: Mapping[str, tuple[str, str | None, bool]],
    read: Callable[[str], ET.Element | None],
) -> _Diagram:
    """A diagram from its frame's relationship ids.

    Args:
        ids: The frame's ``dgm:relIds`` (:func:`diagram_ids`).
        rels: The sheet drawing part's relationships: id → (target as written, part, external).
        read: A part's element tree, or ``None`` when the package does not hold it.
    """
    missing: list[str] = []
    parts: dict[str, str | None] = {}
    for key, label in _PARTS:
        rid = ids.get(key)
        part = rels[rid][1] if rid is not None and rid in rels else None
        parts[label] = part
        if part is None and rid is not None:
            missing.append(f"{label} ({rid})")
    data = read(parts["data"]) if parts["data"] is not None else None
    if parts["data"] is not None and data is None:
        missing.append(f"data ({parts['data']})")
        parts["data"] = None
    drawing_part = None
    shapes: list[_DiagramShape] = []
    if data is not None:
        ext = next((e for e in data.iter() if local(e.tag) == "dataModelExt"), None)
        rid = ext.get("relId") if ext is not None else None
        if rid is None:
            missing.append("drawing")
        elif rid not in rels or rels[rid][1] is None:
            missing.append(f"drawing ({rid})")
        else:
            drawing_part = rels[rid][1]
            root = read(drawing_part) if drawing_part is not None else None
            tree = _first(root, "spTree") if root is not None else None
            if root is None:
                missing.append(f"drawing ({drawing_part})")
                drawing_part = None
            elif tree is not None:
                shapes = _shapes(tree)
    return _Diagram(
        parts["data"], parts["layout"], parts["style"], parts["colors"],
        drawing_part, tuple(shapes), tuple(missing),
    )  # fmt: skip
