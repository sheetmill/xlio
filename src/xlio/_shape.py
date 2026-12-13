"""A shape's or connector's own properties (``xdr:sp``, ``xdr:cxnSp``): geometry, fill, outline.

Read as written, nothing applied: a color keeps its modifiers and theme slot (``DrawingColor``),
an absent attribute is ``None`` (its default is Excel's to apply), a style reference
(``xdr:style``) is kept raw. Lengths stay in EMU, as ``DrawingLine.width``; angles are in degrees
and percentages are fractions, as ``DrawingObject.rotation`` and ``Picture.crop`` give theirs. A
link's target is given, never followed.
"""

from __future__ import annotations

import xml.etree.ElementTree as ET
from collections.abc import Mapping
from dataclasses import dataclass, field
from typing import Literal

from xlio._drawing import DrawingColor, DrawingLine, _color, _first, _line, _rel_attr
from xlio._types import flag, integer, local

_FillKind = Literal["none", "solid", "gradient", "pattern", "picture", "group"]
_FILLS: dict[str, _FillKind] = {
    "noFill": "none",
    "solidFill": "solid",
    "gradFill": "gradient",
    "pattFill": "pattern",
    "blipFill": "picture",
    "grpFill": "group",
}
_ANGLE = 60_000
_PERCENT = 100_000


def _int(element: ET.Element, name: str) -> int | None:
    return integer(element.get(name))


def _fraction(element: ET.Element, name: str) -> float | None:
    value = integer(element.get(name))
    return value / _PERCENT if value is not None else None


def _degrees(element: ET.Element, name: str) -> float | None:
    value = integer(element.get(name))
    return value / _ANGLE if value is not None else None


def _bool(element: ET.Element, name: str) -> bool | None:
    text = element.get(name)
    return None if text is None else flag(text, False)


@dataclass(frozen=True, slots=True)
class _Stop:
    position: float | None
    color: DrawingColor | None


@dataclass(frozen=True, slots=True)
class _Fill:
    kind: _FillKind
    color: DrawingColor | None = None
    pattern: str | None = None
    foreground: DrawingColor | None = None
    background: DrawingColor | None = None
    stops: tuple[_Stop, ...] = ()
    angle: float | None = None
    scaled: bool | None = None
    path: str | None = None
    focus: tuple[float | None, float | None, float | None, float | None] | None = None
    rotate_with_shape: bool | None = None
    source: ET.Element | None = field(default=None, compare=False, repr=False)


@dataclass(frozen=True, slots=True)
class _LineEnd:
    type: str | None
    width: str | None
    length: str | None


@dataclass(frozen=True, slots=True)
class _Outline:
    line: DrawingLine
    head: _LineEnd | None = None
    tail: _LineEnd | None = None
    compound: str | None = None
    cap: str | None = None
    join: str | None = None
    alignment: str | None = None


@dataclass(frozen=True, slots=True)
class _Shadow:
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
class _ShapeProps:
    geometry: str | None = None
    adjustments: tuple[tuple[str, str | None], ...] = ()
    custom: ET.Element | None = field(default=None, compare=False, repr=False)
    fill: _Fill | None = None
    outline: _Outline | None = None
    shadow: _Shadow | None = None
    effects: tuple[str, ...] = ()
    macro: str | None = None
    link: str | None = None
    link_external: bool = False
    style: ET.Element | None = field(default=None, compare=False, repr=False)


def _fill_of(element: ET.Element) -> _Fill | None:
    """The fill an element names among its children (``a:solidFill``, ...), or ``None``."""
    fill = next((c for c in element if local(c.tag) in _FILLS), None)
    if fill is None:
        return None
    kind = _FILLS[local(fill.tag)]
    if kind == "solid":
        return _Fill(kind, color=_color(fill), source=fill)
    if kind == "pattern":
        fg, bg = _first(fill, "fgClr"), _first(fill, "bgClr")
        return _Fill(
            kind,
            pattern=fill.get("prst"),
            foreground=_color(fg),
            background=_color(bg),
            source=fill,
        )
    if kind == "gradient":
        listed = _first(fill, "gsLst")
        stops = tuple(
            _Stop(_fraction(gs, "pos"), _color(gs))
            for gs in (listed if listed is not None else ())
            if local(gs.tag) == "gs"
        )
        lin, path = _first(fill, "lin"), _first(fill, "path")
        to = _first(path, "fillToRect") if path is not None else None
        return _Fill(
            kind,
            stops=stops,
            angle=_degrees(lin, "ang") if lin is not None else None,
            scaled=_bool(lin, "scaled") if lin is not None else None,
            path=path.get("path") if path is not None else None,
            focus=tuple(_fraction(to, k) for k in "ltrb") if to is not None else None,  # type: ignore[arg-type]
            rotate_with_shape=_bool(fill, "rotWithShape"),
            source=fill,
        )
    return _Fill(kind, rotate_with_shape=_bool(fill, "rotWithShape"), source=fill)


def _end(element: ET.Element | None) -> _LineEnd | None:
    if element is None:
        return None
    return _LineEnd(element.get("type"), element.get("w"), element.get("len"))


def _outline(ln: ET.Element) -> _Outline:
    join = next((local(c.tag) for c in ln if local(c.tag) in ("round", "bevel", "miter")), None)
    return _Outline(
        _line(ln),
        _end(_first(ln, "headEnd")),
        _end(_first(ln, "tailEnd")),
        ln.get("cmpd"),
        ln.get("cap"),
        join,
        ln.get("algn"),
    )


def _shadow(element: ET.Element) -> _Shadow:
    return _Shadow(
        _int(element, "blurRad"),
        _int(element, "dist"),
        _degrees(element, "dir"),
        element.get("algn"),
        _bool(element, "rotWithShape"),
        (_fraction(element, "sx"), _fraction(element, "sy")),
        (_degrees(element, "kx"), _degrees(element, "ky")),
        _color(element),
        element,
    )


def read_shape(
    element: ET.Element, rels: Mapping[str, tuple[str, str | None, bool]]
) -> _ShapeProps:
    """The properties of an ``xdr:sp`` or ``xdr:cxnSp``: its ``spPr``, macro, link and style."""
    props = _first(element, "spPr")
    if props is None:
        props = ET.Element("spPr")
    preset, custom = _first(props, "prstGeom"), _first(props, "custGeom")
    listed = _first(preset, "avLst") if preset is not None else None
    adjustments = tuple(
        (gd.get("name") or "", gd.get("fmla"))
        for gd in (listed if listed is not None else ())
        if local(gd.tag) == "gd"
    )
    ln = _first(props, "ln")
    effects: list[str] = []
    shadow = None
    for name in ("effectLst", "effectDag"):
        found = _first(props, name)
        for effect in found if found is not None else ():
            effects.append(local(effect.tag))
            if local(effect.tag) == "outerShdw" and shadow is None:
                shadow = _shadow(effect)
    nv = next((c for c in element if local(c.tag).startswith("nv")), None)
    cnv = _first(nv, "cNvPr") if nv is not None else None
    click = _first(cnv, "hlinkClick") if cnv is not None else None
    link_id = _rel_attr(click, "id") if click is not None else None
    target = rels.get(link_id) if link_id else None
    return _ShapeProps(
        preset.get("prst") if preset is not None else None,
        adjustments,
        custom,
        _fill_of(props),
        _outline(ln) if ln is not None else None,
        shadow,
        tuple(dict.fromkeys(e for e in effects if e != "extLst")),
        element.get("macro") or None,
        target[0] if target is not None else None,
        target[2] if target is not None else False,
        _first(element, "style"),
    )
