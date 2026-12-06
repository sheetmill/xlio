"""Sparkline groups added to a sheet, as Excel saves them.

Behind ``xlio.edit.Sheet.add_sparkline_group``. What Excel saves for a group its Create
Sparklines dialog makes (capture ``sparkline_add``): the sheet's ``extLst`` entry under
:data:`EXT_SPARKLINES` (``xmlns:x14`` on the entry, ``xmlns:xm`` on ``x14:sparklineGroups``), in
its place among the sheet's other entries, each group an ``x14:sparklineGroup`` with its
attributes in the schema's order and their defaults left out, a revision id (``xr2:uid``) where
the sheet declares its namespace, its colors (``x14:colorSeries`` .. ``x14:colorLow``), a date
range's ``xm:f``, then ``x14:sparklines``, each ``x14:sparkline`` its ``xm:f`` and ``xm:sqref``. A
new group goes before the groups the sheet has. Formulas are file text, never parsed.
"""

from __future__ import annotations

import re
import uuid
from collections.abc import Callable, Sequence

from xlio._extlist import add_entry, entry_span
from xlio._restyle import color_element
from xlio._sparklines import EXT_SPARKLINES, SparklineGroup
from xlio._types import Color

__all__ = ["prepare"]

X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
XM = "http://schemas.microsoft.com/office/excel/2006/main"
_COLORS = (("colorSeries", "color_series"), ("colorNegative", "color_negative"),
           ("colorAxis", "color_axis"), ("colorMarkers", "color_markers"),
           ("colorFirst", "color_first"), ("colorLast", "color_last"),
           ("colorHigh", "color_high"), ("colorLow", "color_low"))  # fmt: skip


def _text(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _number(value: float) -> str:
    return str(int(value)) if value == int(value) else repr(value)


def _flag(value: bool) -> str | None:
    return "1" if value else None


def _attrs(g: SparklineGroup, uid: bool) -> str:
    out = [("manualMax", None if g.manual_max is None else _number(g.manual_max)),
           ("manualMin", None if g.manual_min is None else _number(g.manual_min)),
           ("lineWeight", None if g.line_weight == 0.75 else _number(g.line_weight)),
           ("type", None if g.type == "line" else g.type),
           ("dateAxis", _flag(g.date_axis)),
           ("displayEmptyCellsAs",
            None if g.display_empty_cells_as == "zero" else g.display_empty_cells_as),
           ("markers", _flag(g.markers)), ("high", _flag(g.high)), ("low", _flag(g.low)),
           ("first", _flag(g.first)), ("last", _flag(g.last)), ("negative", _flag(g.negative)),
           ("displayXAxis", _flag(g.display_x_axis)), ("displayHidden", _flag(g.display_hidden)),
           ("minAxisType", None if g.min_axis_type == "individual" else g.min_axis_type),
           ("maxAxisType", None if g.max_axis_type == "individual" else g.max_axis_type),
           ("rightToLeft", _flag(g.right_to_left))]  # fmt: skip
    text = "".join(f' {k}="{v}"' for k, v in out if v is not None)
    return text + (f' xr2:uid="{{{str(uuid.uuid4()).upper()}}}"' if uid else "")


def group_element(g: SparklineGroup, uid: bool) -> str:
    """The group's ``x14:sparklineGroup``, as Excel writes it."""
    colors = []
    for tag, name in _COLORS:
        color: Color | None = getattr(g, name)
        if color is not None:
            colors.append(color_element(f"x14:{tag}", color))
    date = "" if g.date_axis_formula is None else f"<xm:f>{_text(g.date_axis_formula)}</xm:f>"
    lines = "".join(
        f"<x14:sparkline><xm:f>{_text(f)}</xm:f><xm:sqref>{_text(at)}</xm:sqref></x14:sparkline>"
        for f, at in g.sparklines
    )
    return (f"<x14:sparklineGroup{_attrs(g, uid)}>{''.join(colors)}{date}"
            f"<x14:sparklines>{lines}</x14:sparklines></x14:sparklineGroup>")  # fmt: skip


def prepare(
    groups: Sequence[SparklineGroup], declares_xr2: bool
) -> tuple[
    dict[str, Callable[[bytes, bytes], bytes | None]],
    dict[str, tuple[Sequence[str], Callable[[bytes], bytes]]],
]:
    """The hook and insert that add ``groups``, the last added first, before the sheet's own."""
    body = "".join(group_element(g, declares_xr2) for g in reversed(groups)).encode()

    def hook(element: bytes, prefix: bytes) -> bytes | None:
        span = entry_span(element, EXT_SPARKLINES)
        if span is None:
            whole = (
                (
                    f'<{prefix.decode()}ext uri="{EXT_SPARKLINES}" xmlns:x14="{X14}">'
                    f'<x14:sparklineGroups xmlns:xm="{XM}">'
                ).encode()
                + body
                + (b"</x14:sparklineGroups></" + prefix + b"ext>")
            )
            return add_entry(element, prefix, EXT_SPARKLINES, whole)
        start, end = span
        entry = element[start:end]
        named = (f'xmlns:x14="{X14}"'.encode(), f'xmlns:xm="{XM}"'.encode())
        if any(n not in entry for n in named):
            raise ValueError("the sheet's sparkline extension names its namespaces otherwise")
        block = re.search(rb"<x14:sparklineGroups\b[^>]*?(/>|>)", entry)
        if block is None:
            raise ValueError("the sheet's sparkline extension is not as Excel writes it")
        if block[1] == b"/>":
            grown = (entry[: block.start()] + block[0][:-2].rstrip() + b">" + body
                     + b"</x14:sparklineGroups>" + entry[block.end() :])  # fmt: skip
        else:
            grown = entry[: block.end()] + body + entry[block.end() :]
        return element[:start] + grown + element[end:]

    def insert(prefix: bytes) -> bytes:
        out = hook(b"", prefix)
        assert out is not None
        return out

    return {"extLst": hook}, {"extLst": ((), insert)}
