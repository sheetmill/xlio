"""The preset shape geometries of ECMA-376 Part 1, 5th edition, as data (:mod:`xlio.presets`).

``presetShapeDefinitions.xml`` is shipped in ``xlio/data`` as Ecma International publishes it, its
notice in ``NOTICE``: 187 entries for 186 presets (``upDownArrow`` is defined twice, identically;
the first is taken), under a root Ecma spells ``presetShapeDefinitons``. Each preset gives its
adjust defaults, guides, connection sites, text rectangle and paths; evaluating the formulas is
the consumer's.

Values follow xlio's rule for drawings, strings spelled as stored and numbers typed, with one
stated exception: a value the schema lets be either a guide's name or a number
(``ST_AdjCoordinate``, ``ST_AdjAngle``: a point's ``x`` and ``y``, an angle, the text rectangle,
``arcTo``'s operands) stays the stored text, since typing only those that look numeric would give
a formula evaluator two kinds of value for one field. A path's own ``w`` and ``h``, which only a
number may give, are typed.
"""

from __future__ import annotations

import functools
import importlib.resources
import xml.etree.ElementTree as ET
from dataclasses import dataclass, field

from xlio._types import flag, integer, local

_FILE = "data/presetShapeDefinitions.xml"


@dataclass(frozen=True, slots=True)
class PresetPath:
    """A path of a preset (``a:path``).

    Attributes:
        width: The path's own coordinate width (``w``), or ``None``: the shape's box.
        height: Its own height (``h``), or ``None``.
        fill: ``fill`` as stored (``none``, ``norm``, ``lighten``, ``lightenLess``, ``darken``,
            ``darkenLess``), or ``None`` when not stated.
        stroke: ``stroke``, or ``None`` when not stated.
        extrusion_ok: ``extrusionOk``, or ``None`` when not stated.
        commands: Its commands in file order, each its element's name (``moveTo``, ``lnTo``,
            ``arcTo``, ``quadBezTo``, ``cubicBezTo``, ``close``) and its operands as stored:
            each point's ``x`` and ``y`` in order, or ``arcTo``'s ``wR``, ``hR``, ``stAng`` and
            ``swAng``; none for ``close``.
    """

    width: int | None = None
    height: int | None = None
    fill: str | None = None
    stroke: bool | None = None
    extrusion_ok: bool | None = None
    commands: tuple[tuple[str, tuple[str, ...]], ...] = ()


@dataclass(frozen=True, slots=True)
class PresetShape:
    """A preset shape's geometry, as Ecma's file defines it.

    Attributes:
        name: Its name, as ``prstGeom prst`` stores it.
        adjustments: Its adjust values' defaults (``a:avLst``): name and formula, in file order.
        guides: Its guides (``a:gdLst``): name and formula, in file order.
        connections: Its connection sites (``a:cxnLst``): angle, ``x`` and ``y``, as stored.
        text_rect: Its text rectangle's left, top, right and bottom (``a:rect``), as stored, or
            ``None`` when it has none.
        paths: Its paths, in file order.
        source: The preset's element, with its handles (``a:ahLst``).
    """

    name: str
    adjustments: tuple[tuple[str, str], ...] = ()
    guides: tuple[tuple[str, str], ...] = ()
    connections: tuple[tuple[str, str, str], ...] = ()
    text_rect: tuple[str, str, str, str] | None = None
    paths: tuple[PresetPath, ...] = ()
    source: ET.Element | None = field(default=None, compare=False, repr=False)


def _guides(element: ET.Element | None) -> tuple[tuple[str, str], ...]:
    return tuple(
        (g.get("name", ""), g.get("fmla", ""))
        for g in (element if element is not None else ())
        if local(g.tag) == "gd"
    )


def _optional_flag(element: ET.Element, name: str) -> bool | None:
    text = element.get(name)
    return None if text is None else flag(text, True)


def _command(element: ET.Element) -> tuple[str, tuple[str, ...]]:
    """A path command and its operands: each point's x and y in order, or arcTo's four."""
    name = local(element.tag)
    if name == "arcTo":
        return name, tuple(element.get(k, "") for k in ("wR", "hR", "stAng", "swAng"))
    points = [p for p in element if local(p.tag) == "pt"]
    return name, tuple(v for p in points for v in (p.get("x", ""), p.get("y", "")))


def _path(element: ET.Element) -> PresetPath:
    return PresetPath(
        integer(element.get("w")),
        integer(element.get("h")),
        element.get("fill"),
        _optional_flag(element, "stroke"),
        _optional_flag(element, "extrusionOk"),
        tuple(_command(c) for c in element),
    )


def _preset(element: ET.Element) -> PresetShape:
    parts = {local(c.tag): c for c in element}
    connections = []
    for cxn in parts.get("cxnLst", ()):
        pos = next((p for p in cxn if local(p.tag) == "pos"), None)
        connections.append(
            (cxn.get("ang", ""), pos.get("x", "") if pos is not None else "",
             pos.get("y", "") if pos is not None else "")
        )  # fmt: skip
    rect = parts.get("rect")
    return PresetShape(
        local(element.tag),
        _guides(parts.get("avLst")),
        _guides(parts.get("gdLst")),
        tuple(connections),
        tuple(rect.get(k, "") for k in "ltrb") if rect is not None else None,  # type: ignore[arg-type]
        tuple(_path(p) for p in parts.get("pathLst", ()) if local(p.tag) == "path"),
        element,
    )


@functools.cache
def _presets() -> dict[str, PresetShape]:
    data = importlib.resources.files("xlio").joinpath(_FILE).read_bytes()
    out: dict[str, PresetShape] = {}
    for element in ET.fromstring(data):
        out.setdefault(local(element.tag), _preset(element))
    return out


def shape_names() -> tuple[str, ...]:
    """The preset shapes' names, in the file's order."""
    return tuple(_presets())


def shape(name: str) -> PresetShape | None:
    """The preset shape of this name, as ``prstGeom prst`` stores it, or ``None``."""
    return _presets().get(name)
