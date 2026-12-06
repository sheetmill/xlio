"""Sparkline groups: the Excel 2010 extension's ``x14:sparklineGroups``.

Excel writes a sheet's sparklines in its ``extLst``, under the extension URI
:data:`EXT_SPARKLINES` ([MS-XLSX] 2.6.x ``CT_SparklineGroups``): per group its settings as
attributes, its colors as ``CT_Color`` children, an optional ``xm:f`` for a date axis, then each
sparkline's data (``xm:f``) and cell (``xm:sqref``). Read here in file order, the attributes by the
schema's types and defaults; what a formula means is the consumer's.
"""

from __future__ import annotations

import xml.etree.ElementTree as ET
from collections.abc import Sequence
from dataclasses import dataclass, field
from typing import Literal

from xlio._types import Color, choice, double, flag, local

__all__ = [
    "EXT_SPARKLINES",
    "SparklineAxisType",
    "SparklineEmptyCells",
    "SparklineGroup",
    "SparklineType",
    "read_sparkline_groups",
]

EXT_SPARKLINES = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"
SparklineType = Literal["line", "column", "stacked"]
_TYPES: tuple[SparklineType, ...] = SparklineType.__args__  # type: ignore[attr-defined]
SparklineEmptyCells = Literal["gap", "zero", "span"]
_EMPTY: tuple[SparklineEmptyCells, ...] = SparklineEmptyCells.__args__  # type: ignore[attr-defined]
SparklineAxisType = Literal["individual", "group", "custom"]
_AXES: tuple[SparklineAxisType, ...] = SparklineAxisType.__args__  # type: ignore[attr-defined]
COLORS = ("color_series", "color_negative", "color_axis", "color_markers", "color_first",
          "color_last", "color_high", "color_low")  # fmt: skip
_COLOR_TAGS = {"colorSeries": "color_series", "colorNegative": "color_negative",
               "colorAxis": "color_axis", "colorMarkers": "color_markers",
               "colorFirst": "color_first", "colorLast": "color_last",
               "colorHigh": "color_high", "colorLow": "color_low"}  # fmt: skip


# The colors of a group Excel's Create Sparklines dialog makes (capture sparkline_add).
_SERIES = Color(rgb="FF376092")
_AXIS = Color(rgb="FF000000")
_POINT = Color(rgb="FFD00000")


@dataclass(frozen=True, slots=True)
class SparklineGroup:
    """A group of sparklines (``x14:sparklineGroup``), in the file's spellings.

    Read from a sheet (:attr:`xlio.Sheet.sparkline_groups`), every field is as written, an absent
    attribute at the schema's default (``display_empty_cells_as`` ``zero``) and an absent color
    ``None``; made to add one (``xlio.edit.Sheet.add_sparkline_group``), the defaults are those of
    a line group Excel's Create Sparklines dialog makes (capture ``sparkline_add``, both
    platforms): empty cells as gaps, the series ``FF376092``, the axis ``FF000000`` and every
    point's color ``FFD00000``. The dialog's win/loss group (``stacked``) also sets ``negative``.

    Attributes:
        sparklines: Each sparkline's data formula and its cell, as written (``xm:f``, in file
            form without ``=``, ``""`` when absent; and ``xm:sqref``, ``"G2"``), in file order.
            Excel's dialog gives each row of the data its own sparkline (each column, when
            the cells are a row).
        type: ``line``, ``column`` or ``stacked`` (win/loss).
        date_axis: The horizontal axis is a date axis, its dates in ``date_axis_formula``.
        date_axis_formula: The date range's formula, or ``None``.
        display_empty_cells_as: How an empty cell shows: ``gap``, ``zero`` or ``span`` (the
            line connects its neighbors).
        markers: A line's points are marked.
        high: The highest point is shown in ``color_high``.
        low: The lowest point is shown in ``color_low``.
        first: The first point is shown in ``color_first``.
        last: The last point is shown in ``color_last``.
        negative: Negative points are shown in ``color_negative``.
        display_x_axis: The horizontal axis is drawn.
        display_hidden: Data in hidden rows and columns is shown.
        right_to_left: The points run right to left.
        min_axis_type: The vertical axis's minimum per sparkline (``individual``), the same for
            the group (``group``) or ``manual_min`` (``custom``).
        max_axis_type: The same for the maximum.
        manual_min: The minimum for ``custom``, or ``None``.
        manual_max: The maximum for ``custom``, or ``None``.
        line_weight: A line's weight in points.
        color_series: The line's or columns' color, or ``None``.
        color_negative: Negative points' color, or ``None``.
        color_axis: The axis's color, or ``None``.
        color_markers: The markers' color, or ``None``.
        color_first: The first point's color, or ``None``.
        color_last: The last point's color, or ``None``.
        color_high: The highest point's color, or ``None``.
        color_low: The lowest point's color, or ``None``.
        source: The element as written.
    """

    sparklines: tuple[tuple[str, str], ...] = ()
    type: SparklineType = "line"
    date_axis: bool = False
    date_axis_formula: str | None = None
    display_empty_cells_as: SparklineEmptyCells = "gap"
    markers: bool = False
    high: bool = False
    low: bool = False
    first: bool = False
    last: bool = False
    negative: bool = False
    display_x_axis: bool = False
    display_hidden: bool = False
    right_to_left: bool = False
    min_axis_type: SparklineAxisType = "individual"
    max_axis_type: SparklineAxisType = "individual"
    manual_min: float | None = None
    manual_max: float | None = None
    line_weight: float = 0.75
    color_series: Color | None = _SERIES
    color_negative: Color | None = _POINT
    color_axis: Color | None = _AXIS
    color_markers: Color | None = _POINT
    color_first: Color | None = _POINT
    color_last: Color | None = _POINT
    color_high: Color | None = _POINT
    color_low: Color | None = _POINT
    source: ET.Element | None = field(default=None, compare=False, repr=False)


def _text(element: ET.Element | None) -> str | None:
    return None if element is None else (element.text or "")


def _sparkline(element: ET.Element) -> tuple[str, str]:
    f = next((c for c in element if local(c.tag) == "f"), None)
    sq = next((c for c in element if local(c.tag) == "sqref"), None)
    return _text(f) or "", (_text(sq) or "").strip()


def _read(element: ET.Element) -> SparklineGroup:
    get = element.get
    colors: dict[str, Color] = {}
    date_formula = None
    sparklines: list[tuple[str, str]] = []
    for child in element:
        name = local(child.tag)
        if name in _COLOR_TAGS:
            colors.setdefault(_COLOR_TAGS[name], Color.read(child))
        elif name == "f" and date_formula is None:
            date_formula = child.text or ""
        elif name == "sparklines":
            sparklines.extend(_sparkline(s) for s in child if local(s.tag) == "sparkline")
    weight = double(get("lineWeight"))
    return SparklineGroup(
        tuple(sparklines),
        choice(get("type"), _TYPES, "line"),
        flag(get("dateAxis"), False),
        date_formula,
        choice(get("displayEmptyCellsAs"), _EMPTY, "zero"),
        flag(get("markers"), False),
        flag(get("high"), False),
        flag(get("low"), False),
        flag(get("first"), False),
        flag(get("last"), False),
        flag(get("negative"), False),
        flag(get("displayXAxis"), False),
        flag(get("displayHidden"), False),
        flag(get("rightToLeft"), False),
        choice(get("minAxisType"), _AXES, "individual"),
        choice(get("maxAxisType"), _AXES, "individual"),
        double(get("manualMin")),
        double(get("manualMax")),
        0.75 if weight is None else weight,
        colors.get("color_series"),
        colors.get("color_negative"),
        colors.get("color_axis"),
        colors.get("color_markers"),
        colors.get("color_first"),
        colors.get("color_last"),
        colors.get("color_high"),
        colors.get("color_low"),
        element,
    )


def read_sparkline_groups(
    extensions: Sequence[tuple[str, ET.Element]],
) -> tuple[SparklineGroup, ...]:
    """The groups of the entries under :data:`EXT_SPARKLINES` (compared exactly), in file order.

    ``extensions``: the sheet's ``extLst`` entries as (URI, element).
    """
    out: list[SparklineGroup] = []
    for uri, ext in extensions:
        if uri != EXT_SPARKLINES:
            continue
        for block in ext:
            if local(block.tag) == "sparklineGroups":
                out.extend(_read(g) for g in block if local(g.tag) == "sparklineGroup")
    return tuple(out)
