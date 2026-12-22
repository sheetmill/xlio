"""A chart part read into a model, each element found again by where it stands (private).

A chart (``c:chartSpace``, ``xl/charts/chartN.xml``) is read whole: its chart groups (one element
per chart type, ``barChart`` to ``bubbleChart``, as stored), their series and the data each
reads, the axes, the title, the legend and the display settings. Strings are given as stored
(``barChart``, ``col``, ``clustered``); numbers and flags typed, a setting the file leaves out as
Excel shows it (:class:`Chart`). What the model does not hold is listed in ``unparsed`` by its
place, and the chart's formatting, manual layout, extensions and every other element stay in the
part as stored: an edit changes the bytes of an element it names (``where``) and no other
(``xlio.edit.Package.chart``).

``where`` names an element by the local names from ``chartSpace`` down, each with its index
among the siblings of that name when not the first (``chart/plotArea/barChart/ser[2]/val``),
and the namespace's usual prefix for an element outside the chart namespace
(``c15:filteredSeriesTitle``); an unknown namespace is written out in braces.

Caches hold the points the file writes, by index: a point the file leaves out (a blank or hidden
cell) is absent. ``ptCount`` is read, never used to make room; the points of a chart count
toward ``ReadLimits.max_cells``.
"""

from __future__ import annotations

import itertools
import re
import xml.etree.ElementTree as ET
import xml.parsers.expat
from collections.abc import Callable, Iterable, Mapping, Sequence
from dataclasses import dataclass, field
from typing import Literal
from xml.sax.saxutils import escape

from xlio._drawing import (
    DrawingFill,
    DrawingLine,
    DrawingObject,
    DrawingShadow,
    TextBody,
    _effects_of,
    _text_body,
)
from xlio._drawing import _fill as _read_fill
from xlio._drawing import _line as _read_line
from xlio._package import LimitError, PackageError
from xlio._types import Unparsed, finite, flag, integer, local

__all__ = [
    "CachePoint",
    "Chart",
    "ChartAxis",
    "ChartData",
    "ChartDataLabels",
    "ChartErrorBars",
    "ChartFormat",
    "ChartGroup",
    "ChartLayout",
    "ChartLegendEntry",
    "ChartMarker",
    "ChartPoint",
    "ChartReference",
    "ChartSeries",
    "ChartTitle",
    "ChartTrendline",
    "ChartUpDownBars",
    "DataChange",
    "ExtensionChange",
    "MultiLevelStrCache",
    "NumCache",
    "StrCache",
    "cache_xml",
    "chart_ids",
    "checked",
    "read_chart",
    "spans",
    "with_changes",
    "with_references",
]

C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
CX = "http://schemas.microsoft.com/office/drawing/2014/chartex"
_PREFIXES = {
    C: "",
    CX: "cx:",
    "http://schemas.openxmlformats.org/drawingml/2006/main": "a:",
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships": "r:",
    "http://schemas.openxmlformats.org/markup-compatibility/2006": "mc:",
    "http://schemas.microsoft.com/office/drawing/2007/8/2/chart": "c14:",
    "http://schemas.microsoft.com/office/drawing/2012/chart": "c15:",
    "http://schemas.microsoft.com/office/drawing/2014/chart": "c16:",
    "http://schemas.microsoft.com/office/drawing/2015/06/chart": "c16r2:",
    "http://schemas.microsoft.com/office/drawing/2017/03/chart": "c16r3:",
    "http://schemas.openxmlformats.org/drawingml/2006/chartDrawing": "cdr:",
}
_GROUPS = frozenset({
    "areaChart", "area3DChart", "lineChart", "line3DChart", "stockChart", "radarChart",
    "scatterChart", "pieChart", "pie3DChart", "doughnutChart", "barChart", "bar3DChart",
    "ofPieChart", "surfaceChart", "surface3DChart", "bubbleChart",
})  # fmt: skip
_AXES = frozenset({"catAx", "valAx", "dateAx", "serAx"})
_DATA = ("tx", "cat", "val", "xVal", "yVal", "bubbleSize")
# what Excel shows where a group has no grouping, and the types without varyColors
_GROUPINGS = {"barChart": "clustered", "lineChart": "standard", "areaChart": "standard"}
_UNVARIED = frozenset({"stockChart", "surfaceChart", "surface3DChart"})
# the types whose series have markers, and a line that may be smoothed; those whose legend lists
# the points
_MARKED = frozenset({"lineChart", "scatterChart", "radarChart"})
_SMOOTHED = frozenset({"lineChart", "scatterChart"})
_POINT_LEGENDS = frozenset({"pieChart", "pie3DChart", "ofPieChart", "doughnutChart"})
_CACHES = frozenset({"numCache", "strCache", "multiLvlStrCache"})


@dataclass(frozen=True, slots=True)
class ChartFormat:
    """An element's own look, as the file states it: its shape and text properties.

    Nothing is applied: what the file leaves out comes from the chart's style or Excel's
    defaults (``Chart.style`` and the style part).

    Attributes:
        fill: Its fill (``spPr``), or ``None`` without one.
        line: Its line or outline (``spPr``'s ``a:ln``), or ``None`` without one.
        effects: Its effects by element name, in file order (``outerShdw``, ``glow``, ...).
        shadow: The first outer shadow among them, or ``None``.
        text: Its text properties (``txPr``): the face, size, bold, italic and color of its
            text in the first paragraph's ``defaults``, its rotation in ``rotation``; ``None``
            without them.
    """

    fill: DrawingFill | None = None
    line: DrawingLine | None = None
    effects: tuple[str, ...] = ()
    shadow: DrawingShadow | None = None
    text: TextBody | None = None


@dataclass(frozen=True, slots=True)
class ChartLayout:
    """An element's manual layout (``layout/manualLayout``), each value as stored.

    Fractions of the chart area. With a mode of ``edge`` (the default) ``x`` and ``y`` are where
    the element's left and top edges are; with ``factor`` they move it from where the automatic
    layout puts it, and ``w`` and ``h`` scale its size.

    Attributes:
        target: ``layoutTarget``: ``inner`` (the plot area without its axis labels) or
            ``outer``, or ``None`` when absent (the plot area: outer).
        x_mode: ``xMode``: ``edge`` or ``factor``, or ``None`` when absent.
        y_mode: ``yMode``, likewise.
        w_mode: ``wMode``, likewise.
        h_mode: ``hMode``, likewise.
        x: ``x``, or ``None``.
        y: ``y``, or ``None``.
        w: ``w``, or ``None``.
        h: ``h``, or ``None``.
    """

    target: str | None = None
    x_mode: str | None = None
    y_mode: str | None = None
    w_mode: str | None = None
    h_mode: str | None = None
    x: float | None = None
    y: float | None = None
    w: float | None = None
    h: float | None = None


@dataclass(frozen=True, slots=True)
class ChartDataLabels:
    """Data labels (``dLbls``) of a chart group or a series, or one point's label (``dLbl``).

    Each value as stored, ``None`` where the file leaves it out.

    Attributes:
        where: The element's place.
        idx: A point's label: the point's index; ``None`` for a group's or series' labels.
        delete: ``delete``: no labels here (the point's, or the series' or group's).
        position: ``dLblPos`` as stored (``ctr``, ``inEnd``, ``inBase``, ``outEnd``, ``l``,
            ``r``, ``t``, ``b``, ``bestFit``), or ``None``.
        show_legend_key: ``showLegendKey``.
        show_val: ``showVal``: the value.
        show_cat_name: ``showCatName``: the category's name.
        show_ser_name: ``showSerName``: the series' name.
        show_percent: ``showPercent``: a pie's or doughnut's share.
        show_bubble_size: ``showBubbleSize``.
        separator: ``separator``'s text, or ``None``.
        num_fmt: ``numFmt formatCode``, or ``None``.
        source_linked: ``numFmt sourceLinked``, or ``None`` without a ``numFmt``.
        show_leader_lines: ``showLeaderLines``, or ``None``.
        leader_lines: The leader lines' look (``leaderLines``), or ``None`` without them; a
            chart other than a pie keeps its own in Office 2013's extension, listed in
            ``unparsed``.
        format: Their look (``spPr``, ``txPr``), or ``None``.
        layout: A point's label moved by hand (``manualLayout``), or ``None``.
        points: A group's or series' labels: each point's own, in file order.
    """

    where: str
    idx: int | None = None
    delete: bool | None = None
    position: str | None = None
    show_legend_key: bool | None = None
    show_val: bool | None = None
    show_cat_name: bool | None = None
    show_ser_name: bool | None = None
    show_percent: bool | None = None
    show_bubble_size: bool | None = None
    separator: str | None = None
    num_fmt: str | None = None
    source_linked: bool | None = None
    show_leader_lines: bool | None = None
    format: ChartFormat | None = None
    layout: ChartLayout | None = None
    points: tuple[ChartDataLabels, ...] = ()
    leader_lines: ChartFormat | None = None


@dataclass(frozen=True, slots=True)
class ChartPoint:
    """A data point's own look (``dPt``), each value as stored.

    Attributes:
        where: The element's place.
        idx: The point's index.
        invert_if_negative: ``invertIfNegative``, or ``None``.
        marker: Its own markers, or ``None``.
        bubble_3d: ``bubble3D``, or ``None``.
        explosion: How far a pie's or doughnut's slice is pulled out, in percent of the
            radius (``explosion``), or ``None``.
        format: Its look (``spPr``), or ``None``.
    """

    where: str
    idx: int | None
    invert_if_negative: bool | None = None
    marker: ChartMarker | None = None
    bubble_3d: bool | None = None
    explosion: int | None = None
    format: ChartFormat | None = None


@dataclass(frozen=True, slots=True)
class ChartUpDownBars:
    """The up-down bars of a line or stock chart (``upDownBars``).

    Attributes:
        gap_width: ``gapWidth`` (percent), or ``None``.
        up: The up bars' look (``upBars``), or ``None`` without the element.
        down: The down bars' look (``downBars``), or ``None`` without the element.
    """

    where: str
    gap_width: int | None = None
    up: ChartFormat | None = None
    down: ChartFormat | None = None


@dataclass(frozen=True, slots=True)
class ChartLegendEntry:
    """A legend entry the file names (``legendEntry``): hidden, or with its own text.

    Attributes:
        idx: The entry's index.
        delete: ``delete``: the entry is not shown.
        format: Its text properties, or ``None``.
    """

    idx: int | None
    delete: bool | None = None
    format: ChartFormat | None = None


@dataclass(frozen=True, slots=True)
class CachePoint:
    """A cached point (``c:pt``).

    Attributes:
        idx: Its index (``idx``).
        text: Its ``c:v`` as stored.
        value: The number it holds, in a number cache; ``None`` where it is no number or the
            cache holds text.
        format_code: Its own ``formatCode``, or ``None``.
    """

    idx: int
    text: str
    value: float | None = None
    format_code: str | None = None


@dataclass(frozen=True, slots=True)
class NumCache:
    """A number cache (``c:numCache``, or a literal's ``c:numLit``)."""

    format_code: str | None
    count: int | None
    points: tuple[CachePoint, ...] = ()


@dataclass(frozen=True, slots=True)
class StrCache:
    """A text cache (``c:strCache``, or a literal's ``c:strLit``)."""

    count: int | None
    points: tuple[CachePoint, ...] = ()


@dataclass(frozen=True, slots=True)
class MultiLevelStrCache:
    """A multi-level category cache (``c:multiLvlStrCache``): its levels, innermost first."""

    count: int | None
    levels: tuple[tuple[CachePoint, ...], ...] = ()


Cache = NumCache | StrCache | MultiLevelStrCache


@dataclass(frozen=True, slots=True)
class ChartData:
    """What a series' ``tx``, ``cat``, ``val``, ``xVal``, ``yVal`` or ``bubbleSize`` holds.

    Attributes:
        where: The element's place (``chart/plotArea/barChart/ser/val``).
        type: The child that holds it, as stored: ``numRef``, ``strRef``, ``multiLvlStrRef``,
            ``numLit``, ``strLit`` or ``v`` (a name typed in); ``None`` where it holds none.
        reference: The reference's text (``c:f``) as stored, for a ``...Ref``; else ``None``.
        cache: The cache stored with a reference, or the literal's points; else ``None``.
        text: A name typed in (``c:v``); else ``None``.
    """

    where: str
    type: str | None
    reference: str | None = None
    cache: NumCache | StrCache | MultiLevelStrCache | None = None
    text: str | None = None


@dataclass(frozen=True, slots=True)
class ChartTrendline:
    """A trendline of a series (``c:trendline``), each value as stored or ``None`` where absent.

    The flags are what Excel shows: one the file leaves out is off in a workbook that says Excel
    2007 saved it and on in any other (see :class:`Chart`).

    Attributes:
        type: ``trendlineType``: ``linear``, ``exp``, ``log``, ``poly``, ``power`` or
            ``movingAvg``.
        name: The name typed in, or ``None`` for Excel's own (``Linear (Sales)``).
        order: A polynomial's order.
        period: A moving average's period.
        forward: How far it goes on past the data, in the x axis's units (periods).
        backward: How far it starts before the data.
        intercept: Where it crosses the value axis, if set.
        disp_r_sqr: Excel shows R-squared beside it (``dispRSqr``).
        disp_eq: Excel shows its equation beside it (``dispEq``).
    """

    where: str
    type: str | None
    name: str | None = None
    order: int | None = None
    period: int | None = None
    forward: float | None = None
    backward: float | None = None
    intercept: float | None = None
    disp_r_sqr: bool = False
    disp_eq: bool = False


@dataclass(frozen=True, slots=True)
class ChartErrorBars:
    """A series' error bars in one direction (``c:errBars``), each value as stored.

    Attributes:
        err_dir: ``errDir``: ``x`` or ``y``; ``None`` where absent, as in a bar or column chart.
        err_bar_type: ``errBarType``: ``both``, ``plus`` or ``minus``.
        err_val_type: ``errValType``, what the amount is: ``fixedVal``, ``percentage``,
            ``stdDev``, ``stdErr`` or ``cust``.
        no_end_cap: Excel draws them without end caps: ``noEndCap``, or where the file has none
            off in a workbook that says Excel 2007 saved it and on in any other (see
            :class:`Chart`).
        val: The amount, of a fixed value, a percentage or a number of standard deviations.
        plus: A custom amount upward (or to the right).
        minus: A custom amount downward (or to the left).
    """

    where: str
    err_dir: str | None
    err_bar_type: str | None
    err_val_type: str | None
    no_end_cap: bool = False
    val: float | None = None
    plus: ChartData | None = None
    minus: ChartData | None = None


@dataclass(frozen=True, slots=True)
class ChartMarker:
    """The markers of a series (``c:marker``).

    Attributes:
        where: The element's place, or the one it would have where the file has none.
        symbol: Their shape (``circle``, ``square``, ...), ``none`` for no markers, or ``auto``:
            Excel's own for the series, which it also shows where the file leaves ``symbol`` or
            the whole element out, whatever the ``marker`` of a line group says.
        size: Their size in points; where the file has none, what Excel shows: 7 for Excel's own,
            5 for another symbol.
        fill: Their own fill, or ``None`` without one: Excel fills them in its automatic color.
        line: Their own border, or ``None`` without one: Excel draws it in its automatic color.
    """

    where: str
    symbol: str = "auto"
    size: int = 7
    fill: DrawingFill | None = None
    line: DrawingLine | None = None


@dataclass(frozen=True, slots=True)
class ChartSeries:
    """A series (``c:ser``) and the data it reads.

    Attributes:
        trendlines: Its trendlines, in file order.
        error_bars: Its error bars, in file order: a scatter or bubble series may have them in
            each direction.
        fill: Its own fill (``spPr``'s), or ``None`` without one.
        line: Its own line (``spPr``'s ``a:ln``): the line of a line or scatter series, whose
            ``fill`` is ``noFill`` where it shows markers alone, and another's outline. ``None``
            without one: Excel draws a line or scatter series' in its automatic color. A line or
            scatter series is in one color where this ``color`` and those of its marker's ``fill``
            and ``line`` are the same.
        marker: Its markers, for a line, scatter or radar series and any with a ``marker``
            element; else ``None``. A series without the element shows Excel's own markers.
        smooth: Excel draws its line smoothed: ``smooth``, or where the file has none off in a
            workbook that says Excel 2007 saved it and on in any other (see :class:`Chart`);
            ``None`` without it in other types than line and scatter charts.
        effects: Its own effects (``spPr``), by element name.
        text: Its text properties (``txPr``), or ``None``.
        data_labels: Its data labels (``dLbls``), or ``None``: the group's apply.
        points: Its points' own looks (``dPt``), in file order.
        invert_if_negative: ``invertIfNegative`` as stored, or ``None``.
        explosion: A pie's or doughnut's slices pulled out, in percent of the radius
            (``explosion``), or ``None``.
    """

    where: str
    idx: int | None
    order: int | None
    tx: ChartData | None = None
    cat: ChartData | None = None
    val: ChartData | None = None
    x_val: ChartData | None = None
    y_val: ChartData | None = None
    bubble_size: ChartData | None = None
    trendlines: tuple[ChartTrendline, ...] = ()
    error_bars: tuple[ChartErrorBars, ...] = ()
    fill: DrawingFill | None = None
    line: DrawingLine | None = None
    marker: ChartMarker | None = None
    smooth: bool | None = None
    effects: tuple[str, ...] = ()
    text: TextBody | None = None
    data_labels: ChartDataLabels | None = None
    points: tuple[ChartPoint, ...] = ()
    invert_if_negative: bool | None = None
    explosion: int | None = None


@dataclass(frozen=True, slots=True)
class ChartGroup:
    """A chart group: one chart type's element in the plot area, its series and settings.

    Attributes:
        type: The element's name as stored (``barChart``, ``lineChart``, ``ofPieChart``, ...).
        bar_dir: ``barDir`` as stored (``col``, ``bar``), for a bar chart; else ``None``.
        grouping: ``grouping``. Where the file has none, what Excel shows: ``clustered`` for a
            ``barChart``, ``standard`` for a ``lineChart`` or ``areaChart``; ``None`` for others.
        vary_colors: Excel colors each point of a single series by itself: ``varyColors``, or
            where the file has none off in a workbook that says Excel 2007 saved it, as
            XlsxWriter's do, and on in any other, as openpyxl's (see :class:`Chart`); a pie
            without it is all one color in the first. ``None`` without it in a stock or surface
            chart, whose types have no such setting.
        gap_width: ``gapWidth`` (percent); 150, which Excel shows, where a ``barChart`` has none;
            else ``None``.
        overlap: ``overlap`` (percent); 0, which Excel shows, where a ``barChart`` has none, a
            stacked one included (its series then stand beside each other); else ``None``.
        ax_ids: The ``axId`` values, in order: the axes it is plotted on.
        data_labels: The group's data labels (``dLbls``), or ``None``.
        scatter_style: A scatter chart's ``scatterStyle`` as stored, or ``None``.
        radar_style: A radar chart's ``radarStyle`` as stored (``standard``, ``marker``,
            ``filled``), or ``None``.
        marker: A line chart's ``marker`` flag as stored, or ``None``.
        first_slice_ang: A pie's or doughnut's first slice's angle in degrees, clockwise from
            the top (``firstSliceAng``), or ``None``.
        hole_size: A doughnut's hole, in percent of its size (``holeSize``), or ``None``.
        drop_lines: A line or area chart's drop lines (``dropLines``), or ``None`` without
            them.
        hi_low_lines: A line or stock chart's high-low lines (``hiLowLines``), or ``None``
            without them.
        up_down_bars: A line or stock chart's up-down bars, or ``None`` without them.
    """

    where: str
    type: str
    series: tuple[ChartSeries, ...] = ()
    bar_dir: str | None = None
    grouping: str | None = None
    vary_colors: bool | None = None
    gap_width: int | None = None
    overlap: int | None = None
    ax_ids: tuple[int, ...] = ()
    data_labels: ChartDataLabels | None = None
    scatter_style: str | None = None
    radar_style: str | None = None
    marker: bool | None = None
    first_slice_ang: int | None = None
    hole_size: int | None = None
    drop_lines: ChartFormat | None = None
    hi_low_lines: ChartFormat | None = None
    up_down_bars: ChartUpDownBars | None = None


@dataclass(frozen=True, slots=True)
class ChartAxis:
    """An axis (``catAx``, ``valAx``, ``dateAx`` or ``serAx``).

    Attributes:
        type: The element's name as stored.
        ax_id: ``axId``.
        cross_ax: ``crossAx``: the axis it crosses.
        delete: Excel does not show it: ``delete``, or where the file has no such element, not
            deleted in a workbook that says Excel 2007 saved it, as XlsxWriter's do, and deleted
            in any other, as openpyxl's (see :class:`Chart`; capture ``axis_missing``).
        ax_pos: ``axPos`` as stored (``b``, ``l``, ``r``, ``t``).
        num_fmt: ``numFmt formatCode``, or ``None``.
        source_linked: ``numFmt sourceLinked``, or where the ``numFmt`` has none off in a workbook
            that says Excel 2007 saved it and on in any other; ``None`` without a ``numFmt``.
        orientation: ``scaling/orientation``: ``minMax``, which Excel shows where the file has
            none, or ``maxMin``.
        min: ``scaling/min``, or ``None``.
        max: ``scaling/max``, or ``None``.
        log_base: ``scaling/logBase``, or ``None``.
        major_unit: ``majorUnit``, or ``None``: Excel works it out.
        minor_unit: ``minorUnit``, or ``None``.
        title: The axis's title, or ``None``.
        major_gridlines: Its major gridlines (``majorGridlines``) and their look, or ``None``
            without them.
        minor_gridlines: Its minor gridlines, likewise.
        major_tick_mark: ``majorTickMark`` as stored (``none``, ``in``, ``out``, ``cross``), or
            ``None``.
        minor_tick_mark: ``minorTickMark``, likewise.
        tick_lbl_pos: ``tickLblPos`` as stored (``nextTo``, ``low``, ``high``, ``none``), or
            ``None``.
        crosses: ``crosses`` as stored (``autoZero``, ``min``, ``max``), or ``None``.
        crosses_at: ``crossesAt``, or ``None``.
        cross_between: ``crossBetween`` as stored (``between``, ``midCat``), or ``None``.
        auto: A category axis's ``auto`` flag as stored, or ``None``.
        lbl_algn: ``lblAlgn`` as stored (``ctr``, ``l``, ``r``), or ``None``.
        lbl_offset: ``lblOffset`` (percent), or ``None``.
        tick_lbl_skip: ``tickLblSkip``: every n-th label shown, or ``None``.
        tick_mark_skip: ``tickMarkSkip``, or ``None``.
        no_multi_lvl_lbl: ``noMultiLvlLbl`` as stored, or ``None``.
        format: Its line and its labels' text properties (``spPr``, ``txPr``), or ``None``.
        base_time_unit: A date axis's ``baseTimeUnit`` as stored (``days``, ``months``,
            ``years``), or ``None``: Excel works it out. On another axis, where the schema has
            none, the element stays in ``Chart.unparsed``.
        major_time_unit: A date axis's ``majorTimeUnit``, likewise.
        minor_time_unit: A date axis's ``minorTimeUnit``, likewise.
    """

    where: str
    type: str
    ax_id: int | None = None
    cross_ax: int | None = None
    delete: bool = False
    ax_pos: str | None = None
    num_fmt: str | None = None
    source_linked: bool | None = None
    orientation: str = "minMax"
    min: float | None = None
    max: float | None = None
    log_base: float | None = None
    major_unit: float | None = None
    minor_unit: float | None = None
    title: ChartTitle | None = None
    major_gridlines: ChartFormat | None = None
    minor_gridlines: ChartFormat | None = None
    major_tick_mark: str | None = None
    minor_tick_mark: str | None = None
    tick_lbl_pos: str | None = None
    crosses: str | None = None
    crosses_at: float | None = None
    cross_between: str | None = None
    auto: bool | None = None
    lbl_algn: str | None = None
    lbl_offset: int | None = None
    tick_lbl_skip: int | None = None
    tick_mark_skip: int | None = None
    no_multi_lvl_lbl: bool | None = None
    format: ChartFormat | None = None
    base_time_unit: str | None = None
    major_time_unit: str | None = None
    minor_time_unit: str | None = None


@dataclass(frozen=True, slots=True)
class ChartTitle:
    """A title (``c:title``).

    From a cell (``tx`` with a ``strRef``), typed in as rich text (``rich``), or Excel's
    automatic one (neither). ``overlay``: Excel shows it over the plot area: ``overlay``, or where
    the file has none off in a workbook that says Excel 2007 saved it and on in any other (see
    :class:`Chart`). ``rich_text``: a typed title's text with its runs and their properties
    (``tx/rich``), or ``None``. ``format``: its box's look and the text properties of a title
    that is not typed (``spPr``, ``txPr``), or ``None``. ``layout``: where it was put by hand,
    or ``None``.
    """

    where: str
    tx: ChartData | None = None
    rich: bool = False
    overlay: bool = False
    rich_text: TextBody | None = None
    format: ChartFormat | None = None
    layout: ChartLayout | None = None


@dataclass(frozen=True, slots=True)
class ChartReference:
    """A reference anywhere in the chart, and its cache.

    Each ``f``, extensions included, and each range an extension holds as ``sqref``
    (``c15:formulaRef``, ``c15:fullRef``), which has no cache.
    """

    where: str
    text: str
    cache: NumCache | StrCache | MultiLevelStrCache | None = None


@dataclass(frozen=True, slots=True)
class Chart:
    """A chart part read.

    Where the file leaves a setting out, the model gives what Excel shows (captures
    ``chart_left_out``, ``axis_missing`` and ``chart_defaults``, both platforms alike). For most
    flags that goes by the program the workbook says saved it: off where that is Excel 2007, as
    XlsxWriter's files say, and on in any other, as openpyxl's. A workbook says Excel 2007 where
    its ``fileVersion`` has the ``appName`` ``xl`` and ``lastEdited`` 4, or where
    ``docProps/app.xml`` names an Office program (``Microsoft Excel``, say) and an
    ``AppVersion`` up to 12. A flag written without its value is read as one left out (capture
    ``chart_bare_values``). Each such setting says so below. The elements in ``unparsed`` are as
    stored.

    Attributes:
        part: The chart part.
        groups: The chart groups in the plot area, in file order.
        axes: The axes, in file order.
        title: The chart's title, or ``None``.
        auto_title_deleted: Excel gives the chart no title by itself: ``autoTitleDeleted``, or
            where the file has none, on in a chart without a title, unless the workbook says
            Excel 2007 saved it: Excel may then title a chart of one series by its name.
        legend: Whether it has a legend.
        legend_pos: ``legend/legendPos``; ``r``, which Excel shows, where the legend has none;
            ``None`` without a legend.
        legend_overlay: Excel shows the legend over the plot area: ``legend/overlay``, or where the
            legend has none off in a workbook that says Excel 2007 saved it and on in any other.
            Never over it, whatever the file says, in a chart of one series whose points vary in
            color (``ChartGroup.vary_colors``), without a trendline, that is no pie or doughnut
            (capture ``chart_legend_overlay``). ``None`` without a legend.
        plot_vis_only: Excel plots no hidden cells: ``plotVisOnly``, or where the file has none
            off in a workbook that says Excel 2007 saved it and on in any other.
        disp_blanks_as: ``dispBlanksAs``, or where the file has none ``gap`` in a workbook that
            says Excel 2007 saved it and ``zero`` in any other.
        style: ``c:style``, or ``None``.
        pivot_source: The pivot table a pivot chart shows (``pivotSource/name``), or ``None``.
        references: Every reference in the part, in file order (series, titles, labels,
            extensions, and the ranges extensions hold as ``sqref``).
        unparsed: The elements under a modeled one that the model does not hold.
        frame: The drawing object that shows it (its name, id and anchor), or ``None``.
        chartex: Whether it is a chart of Excel 2016's newer kinds (``cx:chartSpace``, a
            ``chartEx`` part: a waterfall, a histogram, a map...). Of such a chart only its
            references are modeled; its other elements are in ``unparsed``.
        branch: Where the frame is an ``mc:AlternateContent``, the branch that names this
            chart (``Choice``, a newer kind's chart, or ``Fallback``, the chart older Excel
            shows instead): both are listed, each with the same frame.
        format: The chart area's look and the chart's text properties (``chartSpace``'s
            ``spPr`` and ``txPr``), or ``None``.
        rounded_corners: ``roundedCorners`` as stored, or ``None``.
        plot_format: The plot area's look (``plotArea/spPr``), or ``None``.
        plot_layout: The plot area put by hand (``plotArea/layout``), or ``None``: automatic.
        legend_format: The legend's look and text properties, or ``None``.
        legend_layout: The legend put by hand, or ``None``.
        legend_entries: The legend entries the file names, hidden or with their own text.
    """

    part: str
    groups: tuple[ChartGroup, ...] = ()
    axes: tuple[ChartAxis, ...] = ()
    title: ChartTitle | None = None
    auto_title_deleted: bool | None = None
    legend: bool = False
    legend_pos: str | None = None
    plot_vis_only: bool | None = None
    disp_blanks_as: str | None = None
    style: int | None = None
    pivot_source: str | None = None
    references: tuple[ChartReference, ...] = ()
    unparsed: tuple[Unparsed, ...] = field(default=(), repr=False)
    frame: DrawingObject | None = field(default=None, compare=False, repr=False)
    chartex: bool = False
    branch: Literal["Choice", "Fallback"] | None = None
    legend_overlay: bool | None = None
    format: ChartFormat | None = None
    rounded_corners: bool | None = None
    plot_format: ChartFormat | None = None
    plot_layout: ChartLayout | None = None
    legend_format: ChartFormat | None = None
    legend_layout: ChartLayout | None = None
    legend_entries: tuple[ChartLegendEntry, ...] = ()

    @property
    def series(self) -> tuple[ChartSeries, ...]:
        """Every series of every group, in file order."""
        return tuple(s for g in self.groups for s in g.series)


# Reading ----------------------------------------------------------------------------------------


def _name(tag: str) -> str:
    """An element's name in a place (``where``): its local name, prefixed outside ``c:``."""
    uri, _, name = tag[1:].rpartition("}") if tag.startswith("{") else ("", "", tag)
    prefix = _PREFIXES.get(uri)
    return (prefix if prefix is not None else "{" + uri + "}") + name


_TAG = re.compile(rb"""<(?:[^>"']|"[^"]*"|'[^']*')*>""")


def _tag_end(data: bytes, start: int) -> int:
    """The index just past the tag at ``start`` (quoted attribute values may hold ``>``)."""
    found = _TAG.match(data, start)
    if found is None:
        raise PackageError("a tag that does not end")
    return found.end()


def spans(data: bytes, part: str) -> tuple[ET.Element, dict[str, tuple[int, int]]]:
    """The part parsed, and each element's place mapped to its bytes' span ``(start, end)``.

    A DTD is refused, as for every part xlio reads.
    """
    builder = ET.TreeBuilder()
    # (place, start, the start tag's end if the element is empty, the children's names met)
    stack: list[tuple[str, int, int | None, dict[str, int]]] = []
    places: dict[str, tuple[int, int]] = {}
    parser = xml.parsers.expat.ParserCreate(namespace_separator="}")
    parser.buffer_text = True

    def name(raw: str) -> str:
        return "{" + raw if "}" in raw else raw

    def start(tag: str, attrs: dict[str, str]) -> None:
        tag = name(tag)
        builder.start(tag, {name(k): v for k, v in attrs.items()})
        here = _name(tag)
        if stack:
            parent, _, _, seen = stack[-1]
            k = seen.get(here, 0)
            seen[here] = k + 1
            place = f"{parent}/{here}" if parent else here
            place = place if k == 0 else f"{place}[{k}]"
        else:
            place = ""  # the root, chartSpace
        at = parser.CurrentByteIndex
        head = _tag_end(data, at)
        stack.append((place, at, head if data[head - 2 : head] == b"/>" else None, {}))

    def end(tag: str) -> None:
        builder.end(name(tag))
        place, at, empty_end, _ = stack.pop()
        # an empty element is its one tag; else its end tag ends at the next ">"
        stop = empty_end if empty_end is not None else data.index(b">", parser.CurrentByteIndex) + 1
        places[place] = (at, stop)

    def doctype(*_: object) -> None:
        raise PackageError(f"{part}: a DTD, which xlio does not read")

    parser.StartElementHandler = start
    parser.EndElementHandler = end
    parser.CharacterDataHandler = builder.data
    parser.StartDoctypeDeclHandler = doctype
    parser.EntityDeclHandler = doctype
    try:
        parser.Parse(data, True)
    except xml.parsers.expat.ExpatError as exc:
        raise PackageError(f"{part}: {exc}") from exc
    return builder.close(), places


class _Reader:
    def __init__(self, part: str, limit: int, on: bool) -> None:
        self.part = part
        self.limit = limit
        self.on = on  # what Excel takes most flags for that the part leaves out
        self.points = 0
        self.unparsed: list[Unparsed] = []
        self.references: list[ChartReference] = []

    def flag(self, element: ET.Element, name: str, where: bool = True) -> bool:
        """A flag as Excel shows it; left out, or without a value, on only where ``where`` holds."""
        child = _child(element, name)
        return flag(None if child is None else child.get("val"), self.on and where)

    # places: the element objects mapped to their places, filled by walk()
    def walk(self, root: ET.Element) -> dict[int, str]:
        places: dict[int, str] = {id(root): ""}
        stack = [root]
        while stack:
            parent = stack.pop()
            seen: dict[str, int] = {}
            base = places[id(parent)]
            for child in parent:
                here = _name(child.tag)
                k = seen.get(here, 0)
                seen[here] = k + 1
                place = f"{base}/{here}" if base else here
                places[id(child)] = place if k == 0 else f"{place}[{k}]"
                stack.append(child)
        return places

    def skip(self, element: ET.Element, place: str) -> None:
        self.unparsed.append(Unparsed(f"chartSpace/{place}" if place else "chartSpace", element))

    def point(self, element: ET.Element, number: bool) -> CachePoint | None:
        self.points += 1
        if self.points > self.limit:
            raise LimitError(f"{self.part}: more than the limit of {self.limit} cached points")
        idx = integer(element.get("idx"))
        if idx is None or idx < 0:
            return None
        v = next((c for c in element if local(c.tag) == "v"), None)
        text = (v.text or "") if v is not None else ""
        value = finite(text, float("nan")) if number else float("nan")
        return CachePoint(idx, text, value if value == value else None, element.get("formatCode"))

    def cache(self, element: ET.Element) -> Cache:
        kind = local(element.tag)
        count_element = next((c for c in element if local(c.tag) == "ptCount"), None)
        count = integer(count_element.get("val")) if count_element is not None else None
        if kind == "multiLvlStrCache":
            levels = [self._points(lvl, False) for lvl in element if local(lvl.tag) == "lvl"]
            return MultiLevelStrCache(count, tuple(levels))
        number = kind in ("numCache", "numLit")
        points = self._points(element, number)
        if number:
            code = next((c for c in element if local(c.tag) == "formatCode"), None)
            return NumCache(code.text if code is not None else None, count, points)
        return StrCache(count, points)

    def _points(self, element: ET.Element, number: bool) -> tuple[CachePoint, ...]:
        found = (self.point(p, number) for p in element if local(p.tag) == "pt")
        return tuple(p for p in found if p is not None)

    def data(self, element: ET.Element, place: str) -> ChartData:
        held = next(iter(element), None)
        if held is None:
            return ChartData(place, None)
        kind = local(held.tag)
        if kind == "v":
            return ChartData(place, kind, text=held.text or "")
        if kind in ("numLit", "strLit"):
            return ChartData(place, kind, cache=self.cache(held))
        f = next((c for c in held if local(c.tag) == "f"), None)
        cached = next((c for c in held if local(c.tag) in _CACHES), None)
        return ChartData(
            place,
            kind,
            reference=(f.text or "") if f is not None else None,
            cache=self.cache(cached) if cached is not None else None,
        )


_At = Callable[[ET.Element], str]


def _val(element: ET.Element | None) -> str | None:
    return None if element is None else element.get("val")


def _child(element: ET.Element, name: str) -> ET.Element | None:
    return next((c for c in element if local(c.tag) == name and c.tag.startswith("{" + C)), None)


def _flag(element: ET.Element, name: str) -> bool | None:
    child = _child(element, name)
    return None if child is None else flag(child.get("val"), True)  # CT_Boolean: true by default


def _int(element: ET.Element, name: str) -> int | None:
    return integer(_val(_child(element, name)))


def _format(r: _Reader, e: ET.Element, at: _At) -> ChartFormat | None:
    """An element's ``spPr`` and ``txPr``, or ``None`` where it has neither.

    What its ``spPr`` holds beyond them (3-D settings, a geometry) is listed.
    """
    look, txpr = _child(e, "spPr"), _child(e, "txPr")
    if look is None and txpr is None:
        return None
    for c in look if look is not None else ():
        if local(c.tag) not in _LOOK:
            r.skip(c, at(c))
    effects, shadow = _effects_of(look) if look is not None else ((), None)
    return ChartFormat(
        _read_fill(look) if look is not None else None, _line_of(look), effects, shadow,
        _text_body(txpr) if txpr is not None else None,
    )  # fmt: skip


_LOOK = frozenset({"noFill", "solidFill", "gradFill", "pattFill", "blipFill", "grpFill", "ln",
                   "effectLst", "effectDag"})  # fmt: skip


def _layout(e: ET.Element) -> ChartLayout | None:
    """An element's manual layout, or ``None`` where it has none."""
    holder = _child(e, "layout")
    manual = _child(holder, "manualLayout") if holder is not None else None
    if manual is None:
        return None
    return ChartLayout(
        _val(_child(manual, "layoutTarget")), _val(_child(manual, "xMode")),
        _val(_child(manual, "yMode")), _val(_child(manual, "wMode")),
        _val(_child(manual, "hMode")), _real(manual, "x"), _real(manual, "y"),
        _real(manual, "w"), _real(manual, "h"),
    )  # fmt: skip


def _skip_layout(r: _Reader, e: ET.Element, at: _At) -> None:
    """What a ``layout`` holds beyond its manual layout's values, listed."""
    holder = _child(e, "layout")
    for c in holder if holder is not None else ():
        if local(c.tag) != "manualLayout":
            r.skip(c, at(c))
        else:
            for m in c:
                if local(m.tag) not in _MANUAL:
                    r.skip(m, at(m))


_MANUAL = frozenset({"layoutTarget", "xMode", "yMode", "wMode", "hMode", "x", "y", "w", "h"})
_LABEL_FLAGS = ("showLegendKey", "showVal", "showCatName", "showSerName", "showPercent",
                "showBubbleSize")  # fmt: skip
_LABEL_PARTS = frozenset({"idx", "delete", "layout", "numFmt", "spPr", "txPr", "dLblPos",
                          *_LABEL_FLAGS, "separator", "showLeaderLines",
                          "leaderLines"})  # fmt: skip


def _labels(r: _Reader, e: ET.Element, at: _At, idx: int | None = None) -> ChartDataLabels:
    """A ``dLbls``, or one point's ``dLbl`` (``idx``)."""
    points = []
    for c in e:
        name = local(c.tag) if c.tag.startswith("{" + C) else None
        if name == "dLbl":
            points.append(_labels(r, c, at, _int(c, "idx")))
        elif name == "layout" and idx is not None:
            _skip_layout(r, e, at)
        elif name not in _LABEL_PARTS:
            r.skip(c, at(c))
    num_fmt, separator = _child(e, "numFmt"), _child(e, "separator")
    key, val, cat, ser, percent, bubble = (_flag(e, n) for n in _LABEL_FLAGS)
    return ChartDataLabels(
        at(e), idx, _flag(e, "delete"), _val(_child(e, "dLblPos")), key, val, cat, ser, percent,
        bubble,
        (separator.text or "") if separator is not None else None,
        num_fmt.get("formatCode") if num_fmt is not None else None,
        flag(num_fmt.get("sourceLinked"), r.on) if num_fmt is not None else None,
        _flag(e, "showLeaderLines"), _format(r, e, at), _layout(e) if idx is not None else None,
        tuple(points),
        _shown(r, e, "leaderLines", at),
    )  # fmt: skip


def _title(r: _Reader, c: ET.Element, at: _At) -> ChartTitle:
    tx = _child(c, "tx")
    rich = _child(tx, "rich") if tx is not None else None
    for t in c:
        if local(t.tag) not in ("tx", "overlay", "layout", "spPr", "txPr"):
            r.skip(t, at(t))
    _skip_layout(r, c, at)
    return ChartTitle(
        at(c), None if tx is None or rich is not None else r.data(tx, at(tx)), rich is not None,
        r.flag(c, "overlay"), _text_body(rich) if rich is not None else None, _format(r, c, at),
        _layout(c),
    )  # fmt: skip


def _shown(r: _Reader, e: ET.Element, name: str, at: _At) -> ChartFormat | None:
    """A child element whose presence shows something (gridlines, high-low lines): its look."""
    found = _child(e, name)
    return None if found is None else _format(r, found, at) or ChartFormat()


def read_chart(data: bytes, part: str, limit: int, *, excel_2007: bool = False) -> Chart:
    """A chart part's model (``limit``: the most cached points it may hold).

    ``excel_2007``: the workbook says Excel 2007 saved it, and the flags left out are off.
    """
    root, _ = spans(data, part)
    if local(root.tag) != "chartSpace":
        raise PackageError(f"{part}: not a chart ({local(root.tag)})")
    r = _Reader(part, limit, not excel_2007)
    places = r.walk(root)

    def at(e: ET.Element) -> str:
        return places[id(e)]

    if root.tag == f"{{{CX}}}chartSpace":  # a chartEx part: its references, the rest kept
        for e in root.iter():
            if e.tag == f"{{{CX}}}f" or local(e.tag) == "sqref":
                r.references.append(ChartReference(at(e), e.text or ""))
        for c in root:
            r.skip(c, at(c))
        return Chart(part, references=tuple(r.references), unparsed=tuple(r.unparsed),
                     chartex=True)  # fmt: skip

    # every reference, with the cache beside it
    parents = {id(c): p for p in root.iter() for c in p}
    for e in root.iter():
        if local(e.tag) == "sqref":  # an extension's range (c15:formulaRef, c15:fullRef)
            r.references.append(ChartReference(at(e), e.text or ""))
            continue
        if local(e.tag) != "f":
            continue
        holder = parents.get(id(e))
        cached = None
        if holder is not None:
            beside = next((c for c in holder if local(c.tag) in _CACHES), None)
            cached = r.cache(beside) if beside is not None else None
        r.references.append(ChartReference(at(e), e.text or "", cached))
    r.points = 0  # the series below read the same caches: count them once

    style = _child(root, "style")
    pivot = _child(root, "pivotSource")
    pivot_name = _child(pivot, "name") if pivot is not None else None
    for c in root:
        if local(c.tag) not in (
            "chart",
            "style",
            "pivotSource",
            "roundedCorners",
            "spPr",
            "txPr",
        ) or not c.tag.startswith("{" + C):
            r.skip(c, at(c))
    chart = _child(root, "chart")
    if chart is None:
        raise PackageError(f"{part}: a chart part without its chart")
    title = None
    groups: list[ChartGroup] = []
    axes: list[ChartAxis] = []
    legend = _child(chart, "legend")
    for c in chart:
        name = local(c.tag) if c.tag.startswith("{" + C) else None
        if name == "title":
            title = _title(r, c, at)
        elif name == "plotArea":
            _skip_layout(r, c, at)
            for p in c:
                kind = local(p.tag) if p.tag.startswith("{" + C) else None
                if kind in _GROUPS:
                    groups.append(_group(r, p, kind, at))
                elif kind in _AXES:
                    axes.append(_axis(r, p, kind, at))
                elif kind not in ("layout", "spPr"):
                    r.skip(p, at(p))
        elif name == "legend":
            _skip_layout(r, c, at)
            for t in c:
                if local(t.tag) == "legendEntry":
                    for x in t:
                        if local(x.tag) not in ("idx", "delete", "txPr"):
                            r.skip(x, at(x))
                elif local(t.tag) not in ("legendPos", "overlay", "layout", "spPr", "txPr"):
                    r.skip(t, at(t))
        elif name not in ("autoTitleDeleted", "plotVisOnly", "dispBlanksAs"):
            r.skip(c, at(c))
    plot = _child(chart, "plotArea")
    looks = (
        _format(r, root, at),
        _format(r, plot, at) if plot is not None else None,
        _format(r, legend, at) if legend is not None else None,
        tuple(
            ChartLegendEntry(_int(t, "idx"), _flag(t, "delete"), _format(r, t, at))
            for t in (legend if legend is not None else ())
            if local(t.tag) == "legendEntry"
        ),
    )
    return Chart(
        part,
        tuple(groups),
        tuple(axes),
        title,
        r.flag(chart, "autoTitleDeleted", title is None),
        legend is not None,
        _val(_child(legend, "legendPos")) or "r" if legend is not None else None,
        r.flag(chart, "plotVisOnly"),
        _val(_child(chart, "dispBlanksAs")) or ("zero" if r.on else "gap"),
        integer(_val(style)) if style is not None else None,
        pivot_name.text if pivot_name is not None else None,
        tuple(r.references),
        tuple(r.unparsed),
        legend_overlay=None
        if legend is None
        else r.flag(legend, "overlay") and not _varied_alone(groups),
        format=looks[0],
        rounded_corners=_flag(root, "roundedCorners"),
        plot_format=looks[1],
        plot_layout=_layout(plot) if plot is not None else None,
        legend_format=looks[2],
        legend_layout=_layout(legend) if legend is not None else None,
        legend_entries=looks[3],
    )


def _varied_alone(groups: Sequence[ChartGroup]) -> bool:
    """Whether the chart is one series in varied colors, its legend never over the plot area."""
    if len(groups) != 1 or groups[0].type in _POINT_LEGENDS or not groups[0].vary_colors:
        return False
    return len(groups[0].series) == 1 and not groups[0].series[0].trendlines


def _group(r: _Reader, e: ET.Element, kind: str, at: _At) -> ChartGroup:
    series = []
    labels = None
    for c in e:
        name = local(c.tag) if c.tag.startswith("{" + C) else None
        if name == "ser":
            series.append(_series(r, c, kind, at))
        elif name == "dLbls":
            labels = _labels(r, c, at)
        elif name == "upDownBars":
            for x in c:
                if local(x.tag) not in ("gapWidth", "upBars", "downBars"):
                    r.skip(x, at(x))
                elif local(x.tag) != "gapWidth":
                    for y in x:
                        if local(y.tag) != "spPr":
                            r.skip(y, at(y))
        elif name in ("dropLines", "hiLowLines"):
            for x in c:
                if local(x.tag) != "spPr":
                    r.skip(x, at(x))
        elif name not in _GROUP_PARTS:
            r.skip(c, at(c))
    bars = _child(e, "upDownBars")

    def bar(name: str, shown: int) -> int | None:
        found = _int(e, name)
        return shown if found is None and kind == "barChart" else found

    return ChartGroup(
        at(e),
        kind,
        tuple(series),
        _val(_child(e, "barDir")),
        _val(_child(e, "grouping")) or _GROUPINGS.get(kind),
        _flag(e, "varyColors") if kind in _UNVARIED else r.flag(e, "varyColors"),
        bar("gapWidth", 150),
        bar("overlap", 0),
        tuple(v for c in e if local(c.tag) == "axId" and (v := integer(c.get("val"))) is not None),
        labels,
        _val(_child(e, "scatterStyle")),
        _val(_child(e, "radarStyle")),
        _flag(e, "marker"),
        _int(e, "firstSliceAng"),
        _int(e, "holeSize"),
        _shown(r, e, "dropLines", at),
        _shown(r, e, "hiLowLines", at),
        None
        if bars is None
        else ChartUpDownBars(
            at(bars),
            _int(bars, "gapWidth"),
            _shown(r, bars, "upBars", at),
            _shown(r, bars, "downBars", at),
        ),
    )


def _series(r: _Reader, e: ET.Element, kind: str, at: _At) -> ChartSeries:
    held: dict[str, ChartData] = {}
    trendlines, bars = [], []
    labels, points = None, []
    for c in e:
        name = local(c.tag) if c.tag.startswith("{" + C) else None
        if name in _DATA:
            held[name] = r.data(c, at(c))
        elif name == "trendline":
            trendlines.append(_trendline(r, c, at))
        elif name == "errBars":
            bars.append(_error_bars(r, c, at))
        elif name == "marker":
            for m in c:
                if local(m.tag) not in ("symbol", "size", "spPr"):
                    r.skip(m, at(m))
        elif name == "dLbls":
            labels = _labels(r, c, at)
        elif name == "dPt":
            points.append(_point(r, c, kind, at))
        elif name not in _SERIES_PARTS:
            r.skip(c, at(c))
    look = _child(e, "spPr")
    txpr = _child(e, "txPr")
    line = _line_of(look)
    smooth = r.flag(e, "smooth") if kind in _SMOOTHED else _flag(e, "smooth")
    return ChartSeries(
        at(e), _int(e, "idx"), _int(e, "order"), held.get("tx"), held.get("cat"), held.get("val"),
        held.get("xVal"), held.get("yVal"), held.get("bubbleSize"), tuple(trendlines),
        tuple(bars), _read_fill(look) if look is not None else None, line, _marker(e, kind, at),
        smooth, _effects_of(look)[0] if look is not None else (),
        _text_body(txpr) if txpr is not None else None, labels, tuple(points),
        _flag(e, "invertIfNegative"), _int(e, "explosion"),
    )  # fmt: skip


def _point(r: _Reader, e: ET.Element, kind: str, at: _At) -> ChartPoint:
    for c in e:
        if local(c.tag) not in (
            "idx",
            "invertIfNegative",
            "marker",
            "bubble3D",
            "explosion",
            "spPr",
        ):
            r.skip(c, at(c))
        elif local(c.tag) == "marker":
            for m in c:
                if local(m.tag) not in ("symbol", "size", "spPr"):
                    r.skip(m, at(m))
    found = _child(e, "marker")
    return ChartPoint(
        at(e), _int(e, "idx"), _flag(e, "invertIfNegative"),
        _marker(e, kind, at) if found is not None else None, _flag(e, "bubble3D"),
        _int(e, "explosion"), _format(r, e, at),
    )  # fmt: skip


def _line_of(look: ET.Element | None) -> DrawingLine | None:
    """The line shape properties hold."""
    found = None if look is None else next((c for c in look if local(c.tag) == "ln"), None)
    return None if found is None else _read_line(found)


def _marker(series: ET.Element, kind: str, at: _At) -> ChartMarker | None:
    e = _child(series, "marker")
    if e is None:
        return ChartMarker(f"{at(series)}/marker") if kind in _MARKED else None
    symbol = _val(_child(e, "symbol")) or "auto"
    size, look = _int(e, "size"), _child(e, "spPr")
    return ChartMarker(
        at(e), symbol, size if size is not None else 7 if symbol == "auto" else 5,
        _read_fill(look) if look is not None else None, _line_of(look),
    )  # fmt: skip


def _real(element: ET.Element, name: str) -> float | None:
    value = finite(_val(_child(element, name)), float("nan"))
    return value if value == value else None


def _trendline(r: _Reader, e: ET.Element, at: _At) -> ChartTrendline:
    for c in e:
        if local(c.tag) not in _TRENDLINE_ORDER or local(c.tag) in ("spPr", "trendlineLbl"):
            r.skip(c, at(c))
    name = _child(e, "name")
    return ChartTrendline(
        at(e), _val(_child(e, "trendlineType")), (name.text or "") if name is not None else None,
        _int(e, "order"), _int(e, "period"), _real(e, "forward"), _real(e, "backward"),
        _real(e, "intercept"), r.flag(e, "dispRSqr"), r.flag(e, "dispEq"),
    )  # fmt: skip


def _error_bars(r: _Reader, e: ET.Element, at: _At) -> ChartErrorBars:
    custom = {}
    for c in e:
        name = local(c.tag)
        if name in ("plus", "minus"):
            custom[name] = r.data(c, at(c))
        elif name not in ("errDir", "errBarType", "errValType", "noEndCap", "val"):
            r.skip(c, at(c))
    return ChartErrorBars(
        at(e), _val(_child(e, "errDir")), _val(_child(e, "errBarType")),
        _val(_child(e, "errValType")), r.flag(e, "noEndCap"), _real(e, "val"), custom.get("plus"),
        custom.get("minus"),
    )  # fmt: skip


def _axis(r: _Reader, e: ET.Element, kind: str, at: _At) -> ChartAxis:
    scaling = _child(e, "scaling")
    num_fmt = _child(e, "numFmt")
    for c in e:
        name = local(c.tag)
        if name in ("majorGridlines", "minorGridlines"):
            for x in c:
                if local(x.tag) != "spPr":
                    r.skip(x, at(x))
        elif name not in _AXIS_PARTS and not (kind == "dateAx" and name in _TIME_UNITS):
            r.skip(c, at(c))
    if scaling is not None:
        for c in scaling:
            if local(c.tag) not in ("orientation", "min", "max", "logBase"):
                r.skip(c, at(c))

    def number(name: str) -> float | None:
        if scaling is None:
            return None
        value = finite(_val(_child(scaling, name)), float("nan"))
        return value if value == value else None

    return ChartAxis(
        at(e), kind, _int(e, "axId"), _int(e, "crossAx"), r.flag(e, "delete"),
        _val(_child(e, "axPos")),
        num_fmt.get("formatCode") if num_fmt is not None else None,
        flag(num_fmt.get("sourceLinked"), r.on) if num_fmt is not None else None,
        _val(_child(scaling, "orientation")) or "minMax" if scaling is not None else "minMax",
        number("min"), number("max"), number("logBase"), _real(e, "majorUnit"),
        _real(e, "minorUnit"), _title(r, t, at) if (t := _child(e, "title")) is not None else None,
        _shown(r, e, "majorGridlines", at), _shown(r, e, "minorGridlines", at),
        _val(_child(e, "majorTickMark")), _val(_child(e, "minorTickMark")),
        _val(_child(e, "tickLblPos")), _val(_child(e, "crosses")), _real(e, "crossesAt"),
        _val(_child(e, "crossBetween")), _flag(e, "auto"), _val(_child(e, "lblAlgn")),
        _int(e, "lblOffset"), _int(e, "tickLblSkip"), _int(e, "tickMarkSkip"),
        _flag(e, "noMultiLvlLbl"), _format(r, e, at),
        *(_val(_child(e, n)) if kind == "dateAx" else None for n in _TIME_UNITS),
    )  # fmt: skip


_AXIS_PARTS = frozenset({
    "axId", "scaling", "delete", "axPos", "numFmt", "crossAx", "majorUnit", "minorUnit", "title",
    "majorTickMark", "minorTickMark", "tickLblPos", "crosses", "crossesAt", "crossBetween",
    "auto", "lblAlgn", "lblOffset", "tickLblSkip", "tickMarkSkip", "noMultiLvlLbl", "spPr",
    "txPr",
})  # fmt: skip
# a date axis's own elements, read only there (the schema has them on no other axis)
_TIME_UNITS = ("baseTimeUnit", "majorTimeUnit", "minorTimeUnit")
_GROUP_PARTS = frozenset({
    "barDir", "grouping", "varyColors", "gapWidth", "overlap", "axId", "scatterStyle",
    "radarStyle", "marker", "firstSliceAng", "holeSize",
})  # fmt: skip
_SERIES_PARTS = frozenset({"idx", "order", "smooth", "spPr", "txPr", "invertIfNegative",
                           "explosion"})  # fmt: skip


def chart_ids(anchor: ET.Element) -> list[tuple[str, Literal["Choice", "Fallback"] | None]]:
    """The relationship ids of the charts an anchor names, in file order.

    Each with its branch of an ``mc:AlternateContent`` (``None`` outside one).
    """
    out: list[tuple[str, Literal["Choice", "Fallback"] | None]] = []
    stack: list[tuple[ET.Element, Literal["Choice", "Fallback"] | None]] = [(anchor, None)]
    while stack:
        element, branch = stack.pop()
        name = local(element.tag)
        if name in ("Choice", "Fallback"):
            branch = name  # type: ignore[assignment]
        if name == "chart" and element.tag in (f"{{{C}}}chart", f"{{{CX}}}chart"):
            rid = next((v for k, v in element.attrib.items() if local(k) == "id"), None)
            if rid is not None:
                out.append((rid, branch))
        stack.extend((c, branch) for c in reversed(element))
    return out


# Writing ----------------------------------------------------------------------------------------

_DECLARED = re.compile(rb"""^\s*<\?xml[^>]*?encoding\s*=\s*["']([A-Za-z0-9._-]+)["']""")
_NAME = re.compile(rb"<([^\s/>]+)")


def _utf8(data: bytes) -> bool:
    if data[:2] in (b"\xff\xfe", b"\xfe\xff"):
        return False
    declared = _DECLARED.match(data[:200].removeprefix(b"\xef\xbb\xbf"))
    return declared is None or declared[1].lower() in (b"utf-8", b"utf8")


def _text_of(inner: bytes) -> str | None:
    """An element's text from its stored content, or ``None`` where it is not plain text."""
    try:
        root = ET.fromstring(b"<x>" + inner + b"</x>")
    except ET.ParseError:
        return None
    return None if len(root) else (root.text or "")


def with_references(data: bytes, part: str, references: Mapping[str, str]) -> bytes:
    """The part with each reference at a place given its text (:func:`with_changes`)."""
    return with_changes(data, part, references=references)


_REFS = ("numRef", "strRef", "multiLvlStrRef")
_ROOT = re.compile(rb"<(?![?!])")
_QUOTED = re.compile(rb">[^<]*&quot;")  # a text written with &quot; (attributes always are)
_SPACED = re.compile(rb"\s/>")  # empty tags written with a space before their slash
_TYPES = (*_REFS, "numLit", "strLit", "v")


def _attr(text: str) -> bytes:
    return escape(text, {'"': "&quot;"}).encode("utf-8")


def checked(cache: Cache) -> None:
    """Refuse a cache whose points cannot be written.

    That is an index below 0, out of order, used twice, or past ``count``.
    """
    levels = cache.levels if isinstance(cache, MultiLevelStrCache) else (cache.points,)
    if cache.count is not None and cache.count < 0:
        raise ValueError(f"a cache's count below 0: {cache.count}")
    for points in levels:
        last = -1
        for p in points:
            if p.idx <= last:
                raise ValueError(f"a cache's indexes in order, each once: {p.idx} after {last}")
            if cache.count is not None and p.idx >= cache.count:
                raise ValueError(f"a cache's point {p.idx} past its count of {cache.count}")
            last = p.idx


def cache_xml(
    cache: Cache, prefix: bytes, literal: bool = False, quote: bool = False, spaced: bool = False
) -> bytes:
    """A cache written: ``formatCode``, ``ptCount``, then the points (or each level's).

    An empty cache is one empty tag. ``quote``: write ``"`` in text as ``&quot;``. ``spaced``:
    end an empty tag with `` />``, a space before its slash.
    """
    close = b" />" if spaced else b"/>"
    checked(cache)
    entities = {'"': "&quot;"} if quote else {}

    def points(found: tuple[CachePoint, ...]) -> bytes:
        out = []
        for p in found:
            code = b"" if p.format_code is None else b' formatCode="' + _attr(p.format_code) + b'"'
            v = escape(p.text, entities).encode("utf-8")
            out.append(b"<%spt idx=\"%d\"%s><%sv>%s</%sv></%spt>" % (
                prefix, p.idx, code, prefix, v, prefix, prefix))  # fmt: skip
        return b"".join(out)

    count = b"" if cache.count is None else b'<%sptCount val="%d"%s' % (prefix, cache.count, close)
    if isinstance(cache, MultiLevelStrCache):
        levels = b"".join(
            b"<%slvl>%s</%slvl>" % (prefix, points(lvl), prefix)
            if lvl
            else b"<%slvl%s" % (prefix, close)
            for lvl in cache.levels
        )
        return _element(prefix, b"multiLvlStrCache", count + levels, close)
    if isinstance(cache, NumCache):
        name = b"numLit" if literal else b"numCache"
        code = b""
        if cache.format_code is not None:
            text = escape(cache.format_code, entities).encode("utf-8")
            code = b"<%sformatCode>%s</%sformatCode>" % (prefix, text, prefix)
        held = code + count + points(cache.points)
        return _element(prefix, name, held, close)
    name = b"strLit" if literal else b"strCache"
    return _element(prefix, name, count + points(cache.points), close)


def _element(prefix: bytes, name: bytes, content: bytes, close: bytes = b"/>") -> bytes:
    if not content:
        return b"<%s%s%s" % (prefix, name, close)
    return b"<%s%s>%s</%s%s>" % (prefix, name, content, prefix, name)


@dataclass(frozen=True, slots=True)
class DataChange:
    """What a series' data element is to hold (``Chart.set_data``)."""

    type: str
    reference: str | None = None
    cache: Cache | None = None
    text: str | None = None
    keep_extensions: bool = True


@dataclass(frozen=True, slots=True)
class ExtensionChange:
    """An extension written into an element's ``extLst`` (``Chart.set_extension``)."""

    uri: str
    content: bytes
    namespaces: tuple[tuple[str, str], ...] = ()


_UNSET = object()


def with_changes(
    data: bytes,
    part: str,
    references: Mapping[str, str] = {},
    caches: Mapping[str, Cache | None] = {},
    contents: Mapping[str, DataChange] = {},
    extensions: Mapping[tuple[str, str], ExtensionChange | None] = {},
    removals: Iterable[str] = (),
) -> bytes:
    """The part with the changes given, every other byte as stored.

    ``references``: an ``f`` or ``sqref`` element's place to its text. ``caches``: a data
    element's place (``.../ser/val``) to the cache its reference is to hold, ``None`` for none.
    ``contents``: a data element's place to what it is to hold. ``extensions``: (an element's
    place, an ``ext`` uri) to the extension to write there, ``None`` to remove it.
    ``removals``: the places of elements to remove whole.

    Raises:
        KeyError: A place holds no element of the kind a change needs.
        ValueError: Two changes meet in one element, or a cache cannot be written.
        PackageError: The part is not written in UTF-8.
    """
    if not _utf8(data):
        raise PackageError(f"{part}: written in an encoding other than UTF-8")
    root, places = spans(data, part)
    reader = _Reader(part, 1 << 62, True)
    ids = reader.walk(root) if extensions else {}
    by_place = {ids[id(e)]: e for e in root.iter()} if extensions else {}
    changes: list[tuple[int, int, bytes]] = []

    def span(where: str, what: str) -> tuple[int, int]:
        found = places.get(where)
        if found is None:
            raise KeyError(f"{part}: no {what} at {where!r}")
        return found

    def qname(start: int) -> bytes:
        found = _NAME.match(data, start)
        assert found is not None
        return found[1]

    def prefix_of(start: int) -> bytes:
        name = qname(start)
        return name.rpartition(b":")[0] + b":" if b":" in name else b""

    def inner(start: int, end: int) -> tuple[int, int]:
        """Where an element's content starts and ends (both at its tag's end if it is empty)."""
        head = _tag_end(data, start)
        if data[head - 2 : head] == b"/>":
            return head, head
        return head, data.rindex(b"</", start, end)

    def held_ref(where: str) -> str | None:
        return next((f"{where}/{r}" for r in _REFS if f"{where}/{r}" in places), None)

    for where, text in references.items():
        start, end = span(where, "reference")
        last = where.rpartition("/")[2].partition("[")[0]
        if last.rpartition(":")[2].rpartition("}")[2] not in ("f", "sqref"):
            raise KeyError(f"{part}: no reference at {where!r}")
        head, stop = inner(start, end)
        stored = data[head:stop]
        if head != stop and _text_of(stored) == text:
            continue  # the same reference: its element stays as stored
        quotes = {}
        if b"&quot;" in stored:
            quotes['"'] = "&quot;"
        if b"&apos;" in stored:
            quotes["'"] = "&apos;"
        written = escape(text, quotes).encode("utf-8")
        if head == stop and data[head - 2 : head] == b"/>":  # <c:f/>: given its text inside
            new = data[start : head - 2].rstrip() + b">" + written + b"</" + qname(start) + b">"
        else:
            new = data[start:head] + written + data[stop:end]
        changes.append((start, end, new))

    for where, cache in caches.items():
        span(where, "data element")
        ref = held_ref(where)
        if ref is None:
            raise KeyError(f"{part}: no reference at {where!r} to hold a cache")
        r_start, r_end = places[ref]
        p = prefix_of(r_start)
        old = next((f"{ref}/{c}" for c in _CACHES if f"{ref}/{c}" in places), None)
        quote = old is not None and _QUOTED.search(data, *places[old]) is not None
        spaced = old is not None and _SPACED.search(data, *places[old]) is not None
        written = b"" if cache is None else cache_xml(cache, p, quote=quote, spaced=spaced)
        if old is not None:
            o_start, o_end = places[old]
            kept = b"".join(  # what else the old cache held, its extensions
                data[slice(*places[f"{old}/{k}"])] for k in ("extLst",) if f"{old}/{k}" in places
            )
            if cache is not None and kept:
                written = written[: written.rindex(b"</")] + kept + written[written.rindex(b"</") :]
            changes.append((o_start, o_end, written))
        elif cache is not None:  # none stored: after the f
            f = f"{ref}/f"
            at = places[f][1] if f in places else inner(r_start, r_end)[0]
            changes.append((at, at, written))

    for where, change in contents.items():
        start, end = span(where, "data element")
        if change.type not in _TYPES:
            raise ValueError(f"a data element holds one of {', '.join(_TYPES)}: {change.type!r}")
        p = prefix_of(start)
        t = change.type.encode()
        quote = _QUOTED.search(data, start, end) is not None
        spaced = _SPACED.search(data, start, end) is not None
        if change.type == "v":
            body = b"<%sv>%s</%sv>" % (p, escape(change.text or "").encode("utf-8"), p)
        elif change.type in ("numLit", "strLit"):
            if change.cache is None or isinstance(change.cache, MultiLevelStrCache) or (
                isinstance(change.cache, NumCache) != (change.type == "numLit")):  # fmt: skip
                raise ValueError(f"a {change.type} needs its points as a matching cache")
            body = cache_xml(change.cache, p, literal=True, quote=quote, spaced=spaced)
        else:
            formula = b"<%sf>%s</%sf>" % (p, escape(change.reference or "").encode("utf-8"), p)
            held = b"" if change.cache is None else cache_xml(change.cache, p, quote, spaced)
            old = held_ref(where)
            kept = b""
            if change.keep_extensions and old is not None and f"{old}/extLst" in places:
                kept = data[slice(*places[f"{old}/extLst"])]
            body = b"<%s%s>%s%s%s</%s%s>" % (p, t, formula, held, kept, p, t)
        head, stop = inner(start, end)
        if head == stop and data[head - 2 : head] == b"/>":
            new = data[start : head - 2].rstrip() + b">" + body + b"</" + qname(start) + b">"
        else:
            new = data[start:head] + body + data[stop:end]
        changes.append((start, end, new))

    for (where, uri), ext in extensions.items():
        start, end = span(where, "element")
        p = prefix_of(start)
        lst = f"{where}/extLst"
        stored_ext = None
        if lst in places:
            k = 0
            while (place := f"{lst}/ext" + (f"[{k}]" if k else "")) in places:
                element = by_place.get(place)
                if element is not None and element.get("uri") == uri:
                    stored_ext = place
                    break
                k += 1
        written = b""
        if ext is not None:
            declared = b"".join(
                b' xmlns:%s="%s"' % (n.encode(), _attr(u)) for n, u in ext.namespaces
            )
            written = b'<%sext uri="%s"%s>%s</%sext>' % (p, _attr(uri), declared, ext.content, p)
            _well_formed(written, data, part)
        if stored_ext is not None:
            changes.append((*places[stored_ext], written))
        elif ext is not None and lst in places:
            l_start, l_end = places[lst]
            at = inner(l_start, l_end)[1]
            changes.append((at, at, written))
        elif ext is not None:
            head, stop = inner(start, end)
            if head == stop and data[head - 2 : head] == b"/>":
                new = data[start : head - 2].rstrip() + b"><%sextLst>%s</%sextLst></%s>" % (
                    p, written, p, qname(start))  # fmt: skip
                changes.append((start, end, new))
            else:
                changes.append((stop, stop, b"<%sextLst>%s</%sextLst>" % (p, written, p)))

    changes.extend((*span(where, "element"), b"") for where in removals)

    changes.sort()
    for (_, a_end, _), (b_start, _, _) in itertools.pairwise(changes):
        if b_start < a_end:
            raise ValueError(f"{part}: two changes meet in one element")
    out = bytearray(data)
    for start, end, new in reversed(changes):
        out[start:end] = new
    return bytes(out)


def _well_formed(element: bytes, data: bytes, part: str) -> None:
    """Refuse an extension that is not XML, under the root's own namespace declarations."""
    found = _ROOT.search(data)
    assert found is not None  # the part was parsed
    root = data[found.start() : _tag_end(data, found.start())]
    name = _NAME.match(root)
    assert name is not None
    try:
        ET.fromstring(root[:-1].rstrip(b"/") + b">" + element + b"</" + name[1] + b">")
    except ET.ParseError as exc:
        raise ValueError(f"{part}: an extension that is not XML: {exc}") from exc


_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
_CS = "http://schemas.microsoft.com/office/drawing/2012/chartStyle"


# Excel's default colors for the series of a chart it inserts, by position (capture
# chart_template_series, sixty series): the theme's six accents in turn, then each again with
# the next of nine variations, and from the fifty-fifth series the same again.
_DEFAULT_PALETTE = (
    [("schemeClr", f"accent{k}") for k in range(1, 7)],
    ["", '<a:lumMod val="60000"/>', '<a:lumMod val="80000"/><a:lumOff val="20000"/>',
     '<a:lumMod val="80000"/>', '<a:lumMod val="60000"/><a:lumOff val="40000"/>',
     '<a:lumMod val="50000"/>', '<a:lumMod val="70000"/><a:lumOff val="30000"/>',
     '<a:lumMod val="70000"/>', '<a:lumMod val="50000"/><a:lumOff val="50000"/>'],
)  # fmt: skip


def _palette(colors: bytes | None) -> tuple[list[tuple[str, str]], list[str]]:
    """A colors part's colors (each element's name and ``val``) and variations (as XML).

    Excel's defaults where there is no colors part.
    """
    if colors is None:
        return _DEFAULT_PALETTE
    root = ET.fromstring(colors)
    if root.get("meth", "cycle") != "cycle":
        raise ValueError(f"a colors part of method {root.get('meth')!r}: not modeled")
    found = [(local(e.tag), e.get("val", "")) for e in root if e.tag.startswith(f"{{{_A}}}")]
    variations = ["".join(f'<a:{local(c.tag)} val="{c.get("val", "")}"/>' for c in v)
                  for v in root if v.tag == f"{{{_CS}}}variation"]  # fmt: skip
    if not found:
        raise ValueError("a colors part without colors")
    return found, variations or [""]


def _color(palette: tuple[list[tuple[str, str]], list[str]], index: int) -> bytes:
    found, variations = palette
    name, val = found[index % len(found)]
    variation = variations[(index // len(found)) % len(variations)]
    if not variation:
        return f'<a:{name} val="{val}"/>'.encode()
    return f'<a:{name} val="{val}">{variation}</a:{name}>'.encode()


# the chart types whose added series Excel was recorded formatting (captures
# chart_template_series, chart_kind_changes and chart_insert_axis)
SERIES_ADDED = frozenset({"barChart", "lineChart", "scatterChart", "areaChart", "radarChart",
                          "pieChart", "doughnutChart"})  # fmt: skip
# the types whose every series is colored by point, each ring alike (chart_insert_axis)
_RINGS = ("pieChart", "doughnutChart")


def with_series(
    data: bytes, part: str, groups: Sequence[str], colors: bytes | None, *, bare: bool = False
) -> bytes:
    """The part with a series added to each chart group of ``groups``, in turn.

    Each a copy of its group's first series, numbered one past the chart's highest ``idx`` and
    ``order``, its ``c16:uniqueId`` the first series' with the new number, and the first series'
    color replaced by the one ``colors`` (a colors part, or Excel's defaults without one) gives the
    new number. ``bare``, a stored chart without a style part: the copy has no look, labels, points,
    trendlines or error bars of its own (capture ``chart_change``, case ``data_wider``).
    """
    palette = _palette(colors)
    for group in groups:
        _, places = spans(data, part)
        first = places[f"{group}/ser"]
        last = max(e for p, (_, e) in places.items()
                   if re.fullmatch(re.escape(group) + r"/ser(?:\[\d+\])?", p))  # fmt: skip
        number = max((int(v) for p, (b, e) in places.items()
                      if re.fullmatch(r"chart/plotArea/\w+(?:\[\d+\])?/ser(?:\[\d+\])?/idx", p)
                      for v in re.findall(rb'val="(\d+)"', data[b:e])),
                     default=-1) + 1  # a series' own, not its points'  # fmt: skip
        order = max((int(v) for v in re.findall(rb'<(?:[\w.-]+:)?order val="(\d+)"/>', data)),
                    default=-1) + 1  # fmt: skip
        copy = data[slice(*first)]
        if bare:
            at = re.compile(re.escape(f"{group}/ser/") + r"(\w+)(?:\[\d+\])?")
            own_look = [held for p, held in places.items()
                        if (m := at.fullmatch(p)) and m[1] in _OWN_LOOK]  # fmt: skip
            shapes = [(b - first[0], e - first[0], b"") for b, e in own_look]
            copy = _applied(copy, shapes)
        held = re.search(rb'<(?:[\w.-]+:)?idx val="(\d+)"/>', copy)
        own = int(held[1]) if held else 0
        copy = re.sub(rb'(<(?:[\w.-]+:)?idx val=")\d+("/>)', rb"\g<1>%d\2" % number, copy, count=1)
        copy = re.sub(rb'(<(?:[\w.-]+:)?order val=")\d+("/>)', rb"\g<1>%d\2" % order, copy, count=1)
        copy = re.sub(rb'(uniqueId val="\{)[0-9A-Fa-f]{8}(-)', rb"\g<1>%08X\2" % number, copy)
        if not group.rpartition("/")[2].startswith(_RINGS):  # a ring keeps its points' colors
            copy = copy.replace(_color(palette, own), _color(palette, number))
        data = data[:last] + copy + data[last:]
    return data


# Insert > Chart's hidden series line (a stock chart's, a scatter chart's with markers) by the
# workbook's defaultThemeVersion (capture chart_theme_version, both platforms): each version
# measured, and the width; a line chart's drawn line stays 28575 at every one
_HIDDEN_LINE = ((124226, 28575), (153222, 28575), (164011, 28575), (166925, 19050), (202300, 38100))
_TEMPLATE_HIDDEN = b'<a:ln w="28575" cap="rnd"><a:noFill/>'
_HIDDEN_PLACE = r"chart/plotArea/(?:stockChart|scatterChart)(?:\[\d+\])?/ser(?:\[\d+\])?/spPr/a:ln"


def hidden_line_width(version: int | None, theme: bytes | None) -> int:
    """The width Insert > Chart gives a series line it hides, in EMU.

    By the workbook's ``defaultThemeVersion`` (capture ``chart_theme_version``, both platforms):
    28575 at 124226, 153222 and 164011, 19050 at 166925, 38100 at 202300. A version between or
    beyond those takes the nearest measured one below it (the lowest for one below 124226): xlio's
    choice, not measured. Without a version the theme decides, by its line styles
    (``a:fmtScheme/a:lnStyleLst``: in that capture the width follows that list alone): three
    times its first line's width, as the three themes measured give it, each theme's widths
    recorded with its cases (captures ``chart_theme_lines`` and ``chart_theme_2013``: the 2007
    theme's 9525, 28575; the 2013 to 2022 theme's 6350, 19050; the 2023 theme's 12700, 38100).
    For other themes that rule is xlio's choice; without a theme, 28575.
    """
    if version is not None:
        below = [w for v, w in _HIDDEN_LINE if v <= version]
        return below[-1] if below else _HIDDEN_LINE[0][1]
    lines = re.search(rb"<(?:\w+:)?lnStyleLst>\s*<(?:\w+:)?ln\b[^>]*?\bw=\"(\d+)\"", theme or b"")
    return 3 * int(lines[1]) if lines else 28575


def with_hidden_line_width(data: bytes, part: str, width: int) -> bytes:
    """The part with its hidden stock and scatter series lines ``width`` wide.

    Each as Insert > Chart's templates hide it (``a:ln w="28575" cap="rnd"`` without fill); the
    width from :func:`hidden_line_width`.
    """
    if width == 28575 or _TEMPLATE_HIDDEN not in data:
        return data
    _, places = spans(data, part)
    changes = []
    for place, (start, end) in places.items():
        hidden = data[start:end].startswith(_TEMPLATE_HIDDEN)
        if hidden and re.fullmatch(_HIDDEN_PLACE, place):
            changes.append((start, start + len(b'<a:ln w="28575"'), b'<a:ln w="%d"' % width))
    return _applied(data, changes)


def with_ring_points(data: bytes, part: str, colors: bytes | None) -> bytes:
    """The part with each series of a pie or doughnut group colored point by point.

    As Excel's Insert > Chart writes them (capture ``chart_insert_axis``, both platforms): in a
    group that varies its colors, each series has a ``dPt`` for each point of its values' cache,
    each in the color the colors part (or Excel's defaults) gives the point's position, every
    ring alike. A point's ``dPt`` the series holds is kept; one missing is a copy of its first
    ``dPt`` in the point's color; one past the cache's count goes. A group or a series without
    such points, or whose values have no cache, is left as it is.

    The legend of a pie or doughnut whose points have no categories states its text left to
    right (its paragraph's ``rtl="0"``), as Excel writes it (capture ``chart_insert_bare``, both
    platforms).
    """
    if b"pieChart" not in data and b"doughnutChart" not in data:
        return data
    _, places = spans(data, part)
    changes: list[tuple[int, int, bytes]] = []
    for group in places:
        if not re.fullmatch(r"chart/plotArea/(?:pieChart|doughnutChart)(?:\[\d+\])?", group):
            continue
        vary = places.get(f"{group}/varyColors")
        if vary is None or b'val="0"' in data[slice(*vary)]:
            continue
        palette = _palette(colors)
        series = [p for p in places if re.fullmatch(re.escape(group) + r"/ser(?:\[\d+\])?", p)]
        for ser in series:
            points = sorted((places[p], p) for p in places
                            if re.fullmatch(re.escape(ser) + r"/dPt(?:\[\d+\])?", p))  # fmt: skip
            count = places.get(f"{ser}/val/numRef/numCache/ptCount")
            if not points or count is None:
                continue
            total = int(re.findall(rb'val="(\d+)"', data[slice(*count)])[0])
            first = data[slice(*points[0][0])]
            index = re.compile(rb'(<(?:[\w.-]+:)?idx val=")(\d+)("/>)')
            held = {}
            for span, _ in points:
                found = index.search(data[slice(*span)])
                if found is None:
                    raise ValueError(f"{part}: a data point without its index at {ser!r}")
                held[int(found[2])] = span
            color = _color(palette, int(index.search(first)[2]))  # type: ignore[index]
            if color not in first:
                continue  # a point of its own look: not colored by position
            for k, span in held.items():
                if k >= total:
                    changes.append((*span, b""))
            made = b"".join(
                index.sub(rb"\g<1>%d\3" % k, first.replace(color, _color(palette, k)), count=1)
                for k in range(total) if k not in held
            )  # fmt: skip
            if made:
                at = max(e for (_, e), _ in points)
                changes.append((at, at, made))
        para = places.get("chart/legend/txPr/a:p/a:pPr")
        if f"{group}/ser/cat" not in places and para is not None and group == groups_first(places):
            head = data[para[0] : _tag_end(data, para[0])]
            if b" rtl=" not in head:  # a legend of points without labels (chart_insert_bare)
                at = para[0] + len(b"<a:pPr")
                changes.append((at, at, b' rtl="0"'))
    return _applied(data, changes)


def groups_first(places: Mapping[str, tuple[int, int]]) -> str | None:
    """The plot area's first chart group holding a series."""
    return next((p for p in places if re.fullmatch(r"chart/plotArea/\w+?(?:\[\d+\])?", p)
                 and f"{p}/ser" in places), None)  # fmt: skip


_OWN_LOOK = ("spPr", "pictureOptions", "dPt", "dLbls", "trendline", "errBars")
_NO_LOOK = {
    "lnRef": b"<a:ln><a:noFill/></a:ln>",
    "fillRef": b"<a:noFill/>",
    "effectRef": b"<a:effectLst/>",
}
_DEFAULTS = {"b": "0", "i": "0", "u": "none", "strike": "noStrike", "baseline": "0"}
_ORDER = ("sz", "b", "i", "u", "strike", "kern", "spc", "baseline")


def _xml_of(element: ET.Element) -> bytes:
    """An element of the DrawingML main namespace, written with the prefix ``a``."""
    attrs = "".join(f' {k}="{v}"' for k, v in element.attrib.items())
    inner = b"".join(_xml_of(c) for c in element)
    name = local(element.tag)
    return (f"<a:{name}{attrs}/>".encode() if not len(element)
            else f"<a:{name}{attrs}>".encode() + inner + f"</a:{name}>".encode())  # fmt: skip


def styled(style: bytes, entry: str, body: str, lang: str) -> tuple[bytes, bytes]:
    """The ``spPr`` and ``txPr`` Excel writes for an element from a style part's ``entry``.

    Its line, fill and effect references at index 0 give no line, no fill and no effects; its
    font reference gives the text's color and the theme's fonts (``minor``: ``+mn-lt``...), its
    ``defRPr`` the text's size and settings, Excel's defaults for the rest (capture
    ``chart_features``). ``body`` is the ``bodyPr``'s attributes, ``lang`` the paragraph's.
    """
    root = ET.fromstring(style)
    found = root.find(f"{{{_CS}}}{entry}")
    if found is None:
        raise ValueError(f"the chart's style part has no {entry} entry")
    for ref in ("fillRef", "lnRef", "effectRef"):
        held = found.find(f"{{{_CS}}}{ref}")
        if held is None or held.get("idx") != "0":
            raise ValueError(f"a style entry whose {ref} is not 0: not modeled")
    fill = _NO_LOOK["fillRef"] + _NO_LOOK["lnRef"] + _NO_LOOK["effectRef"]
    font = found.find(f"{{{_CS}}}fontRef")
    if font is None or font.get("idx") not in ("minor", "major"):
        raise ValueError(f"a style entry {entry} without a minor or major font: not modeled")
    face = "mn" if font.get("idx") == "minor" else "mj"
    color = b"".join(_xml_of(c) for c in font)
    given = found.find(f"{{{_CS}}}defRPr")
    attrs = {**_DEFAULTS, **(dict(given.attrib) if given is not None else {})}
    run = "".join(f' {k}="{attrs[k]}"' for k in _ORDER if k in attrs)
    sp = b"<c:spPr>" + fill + b"</c:spPr>"
    tx = (f"<c:txPr><a:bodyPr {body}/><a:lstStyle/><a:p><a:pPr><a:defRPr{run}>".encode()
          + (b"<a:solidFill>" + color + b"</a:solidFill>" if color else b"")
          + f'<a:latin typeface="+{face}-lt"/><a:ea typeface="+{face}-ea"/>'
            f'<a:cs typeface="+{face}-cs"/></a:defRPr></a:pPr>'
            f'<a:endParaRPr lang="{lang}"/></a:p></c:txPr>'.encode())  # fmt: skip
    return sp, tx


_LEGEND_BODY = ('rot="0" spcFirstLastPara="1" vertOverflow="ellipsis" vert="horz" wrap="square" '
                'anchor="ctr" anchorCtr="1"')  # fmt: skip


# Excel's look for a legend it adds to a chart of its default style (capture chart_features):
# no fill, line or effects; 9 pt text, tx1 at 65% with a 35% lighter offset, the minor fonts.
_DEFAULT_LEGEND = (
    b"<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr>",
    b"<c:txPr><a:bodyPr " + _LEGEND_BODY.encode() + b'/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"'
    b' b="0" i="0" u="none" strike="noStrike" kern="1200" baseline="0"><a:solidFill><a:schemeClr '
    b'val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></a:solidFill><a:latin '
    b'typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:pPr>'
    b'<a:endParaRPr lang="%s"/></a:p></c:txPr>',
)


def with_legend(
    data: bytes, part: str, position: str | None, style: bytes | None, *, bare: bool = False
) -> bytes:
    """The part with its legend at ``position`` (``legendPos``), or without one (``None``).

    A legend the chart has keeps every element but its position; a new one is written as Excel
    adds it (capture ``chart_features``): after the plot area, its position, no overlay, and
    its look from the style part's ``legend`` entry, or Excel's look for its default style
    without one; ``bare``, without a look (capture ``chart_change``).
    """
    root, places = spans(data, part)
    held = places.get("chart/legend")
    if position is None:
        return data if held is None else data[: held[0]] + data[held[1] :]
    if held is not None:
        pos = places.get("chart/legend/legendPos")
        if pos is not None:
            return data[: pos[0]] + b'<c:legendPos val="%s"/>' % position.encode() + data[pos[1] :]
        head = _tag_end(data, held[0])
        return data[:head] + b'<c:legendPos val="%s"/>' % position.encode() + data[head:]
    lang_element = root.find(f"{{{C}}}lang")
    lang = lang_element.get("val", "en-US") if lang_element is not None else "en-US"
    if bare:
        sp = tx = b""
    elif style is None:
        sp, tx = _DEFAULT_LEGEND[0], _DEFAULT_LEGEND[1] % lang.encode()
    else:
        sp, tx = styled(style, "legend", _LEGEND_BODY, lang)
    legend = b'<c:legend><c:legendPos val="%s"/><c:overlay val="0"/>' % position.encode()
    legend += sp + tx + b"</c:legend>"
    after = places.get("chart/plotArea")
    if after is None:
        raise KeyError(f"{part}: no plot area to put a legend after")
    return data[: after[1]] + legend + data[after[1] :]


_TITLE_BODY = ('rot="%d" spcFirstLastPara="1" vertOverflow="ellipsis" vert="horz" wrap="square" '
               'anchor="ctr" anchorCtr="1"')  # fmt: skip
# Excel's look for a title it adds to a chart of its default style (capture chart_features): tx1
# at 65% with a 35% lighter offset, the chart's 14 pt and an axis's 10 pt.
_TITLE_LOOK = _DEFAULT_LEGEND[1].replace(_LEGEND_BODY.encode(), b"%(body)s")
_TITLE_LOOK = _TITLE_LOOK.replace(b"%s", b"%(lang)s").replace(b'sz="900"', b'sz="%(size)s"')
# the elements a title is written before, the first of them its chart or axis holds
_AFTER_TITLE = {
    "chart": ("autoTitleDeleted", "pivotFmts", "view3D", "floor", "sideWall", "backWall",
              "plotArea"),
    "axis": ("numFmt", "majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx"),
}  # fmt: skip


def _lang(root: ET.Element) -> str:
    element = root.find(f"{{{C}}}lang")
    return element.get("val", "en-US") if element is not None else "en-US"


def _new_title_look(
    style: bytes | None, where: str, vertical: bool, lang: str
) -> tuple[bytes, bytes]:
    """The ``spPr`` and ``txPr`` of a title Excel adds at ``where``."""
    body = _TITLE_BODY % (-5400000 if vertical else 0)
    if style is not None:
        return styled(style, "title" if where == "chart" else "axisTitle", body, lang)
    tx = _TITLE_LOOK % {b"body": body.encode(), b"lang": lang.encode(),
                        b"size": b"1400" if where == "chart" else b"1000"}  # fmt: skip
    if where == "chart":
        tx = tx.replace(b'kern="1200" baseline', b'kern="1200" spc="0" baseline')
    return _DEFAULT_LEGEND[0], tx


def with_title(
    data: bytes,
    part: str,
    title: tuple[str, str] | None,
    where: str = "chart",
    *,
    style: bytes | None = None,
    fresh: bool = True,
) -> bytes:
    """The part with its chart's title, or the title of the axis at ``where``, set.

    ``None`` removes it, a chart's marked deleted (``autoTitleDeleted``); ``("text", t)`` gives it
    the text ``t``, ``("reference", f)`` a reference to a cell, without a cache. A typed title's
    text changes in its run alone; otherwise the title's properties go with it, from its
    ``txPr`` into the ``rich`` text or back, as Excel moves them in a chart read from a file
    (capture ``chart_change``). In a chart this edit added (``fresh``), as in the session
    that inserts one, the ``txPr`` stays beside the text (capture ``chart_features``). A title the
    chart or axis lacks is added: in the look of the chart's style part, or of Excel's default
    style in a chart this edit added, and bare in a stored chart without a style part (both
    captures, both platforms).

    Raises:
        KeyError: No chart or axis at ``where``.
        ValueError: A typed title of several runs, whose text is not one to change.
    """
    root, places = spans(data, part)
    if where not in places:
        raise KeyError(f"{part}: no axis at {where!r}")
    lang = _lang(root)
    at = f"{where}/title"
    held = places.get(at)
    deleted = places.get("chart/autoTitleDeleted") if where == "chart" else None
    changes: list[tuple[int, int, bytes]] = []
    if title is None:
        if held is not None:
            data = _applied(data, [(*held, b"")])
        if where != "chart":
            return data
        _, places = spans(data, part)  # without it, Excel may title the chart by itself
        mark = b'<c:autoTitleDeleted val="1"/>'
        return _applied(data, [_put(data, places, "chart", "autoTitleDeleted", mark, _CHART_ORDER)])
    if deleted is not None and held is None:
        changes.append((*deleted, b'<c:autoTitleDeleted val="0"/>'))
    kind, text = title

    def rich(body: bytes, para: bytes) -> bytes:
        run = f'<a:r><a:rPr lang="{lang}"/><a:t>{escape(text)}</a:t></a:r>'.encode()
        return (b"<c:tx><c:rich>" + body + b"<a:lstStyle/><a:p>" + para + run
                + b"</a:p></c:rich></c:tx>")  # fmt: skip

    reference = b"<c:tx><c:strRef><c:f>" + escape(text).encode() + b"</c:f></c:strRef></c:tx>"
    bare = (b"<a:bodyPr/>", b"<a:pPr><a:defRPr/></a:pPr>")
    if held is None:
        if not fresh and style is None:
            new = rich(*bare) if kind == "text" else reference
            new += b'<c:overlay val="0"/>'
        else:
            side = places.get(f"{where}/axPos")
            upright = side is not None and data[slice(*side)].endswith((b'"l"/>', b'"r"/>'))
            sp, own = _new_title_look(style, where, upright, lang)
            body, para = _text_look(own)
            new = rich(body, para) if kind == "text" else reference
            new += b'<c:overlay val="0"/>' + sp + own
        names = _AFTER_TITLE["chart" if where == "chart" else "axis"]
        spot = next((places[f"{where}/{n}"][0] for n in names if f"{where}/{n}" in places), None)
        if spot is None:
            raise KeyError(f"{part}: nothing at {where!r} to put a title before")
        changes.append((spot, spot, b"<c:title>" + new + b"</c:title>"))
        return _applied(data, changes)
    old, txpr = places.get(f"{at}/tx"), places.get(f"{at}/txPr")
    typed = f"{at}/tx/rich"
    if typed in places:
        runs = [p for p in places if re.fullmatch(
            re.escape(typed) + r"/a:p(?:\[\d+\])?/a:(?:r|fld|br)(?:\[\d+\])?", p)]  # fmt: skip
        if kind == "text":
            cell = places.get(f"{runs[0]}/a:t") if len(runs) == 1 else None
            if cell is None:
                raise ValueError(f"{part}: a title typed in {len(runs)} pieces: how Excel writes "
                                 "another text is not recorded")  # fmt: skip
            changes.append((*cell, b"<a:t>" + escape(text).encode() + b"</a:t>"))
            return _applied(data, changes)
        assert old is not None
        changes.append((*old, reference))
        if txpr is None:  # the typed text's look becomes the title's
            held_para = places.get(f"{typed}/a:p/a:pPr")
            moved = (b"<c:txPr>" + data[slice(*places[f"{typed}/a:bodyPr"])] + b"<a:lstStyle/><a:p>"
                  + (data[slice(*held_para)] if held_para is not None else bare[1])
                  + b'<a:endParaRPr lang="%s"/></a:p></c:txPr>' % lang.encode())  # fmt: skip
            after = max(places[f"{at}/{n}"][1] for n in ("tx", "layout", "overlay", "spPr")
                        if f"{at}/{n}" in places)  # fmt: skip
            changes.append((after, after, moved))
        return _applied(data, changes)
    new = reference
    if kind == "text":
        new = rich(*(_text_look(data[slice(*txpr)]) if txpr is not None else bare))
        if txpr is not None and not fresh:
            changes.append((*txpr, b""))
    if old is None:
        head = _tag_end(data, held[0])
        if data[head - 2 : head] == b"/>":
            changes.append((*held, b"<c:title>" + new + b"</c:title>"))
        else:
            changes.append((head, head, new))
    else:
        changes.append((*old, new))
    return _applied(data, changes)


def _text_look(tx: bytes) -> tuple[bytes, bytes]:
    """A ``txPr``'s ``bodyPr`` and first paragraph's ``pPr``."""
    body = re.search(rb"<a:bodyPr\b[^>]*?(?:/>|>.*?</a:bodyPr>)", tx, re.S)
    para = re.search(rb"<a:pPr\b[^>]*?(?:/>|>.*?</a:pPr>)", tx, re.S)
    return (body[0] if body else b"<a:bodyPr/>"), (para[0] if para else b"<a:pPr/>")


def _applied(data: bytes, changes: Iterable[tuple[int, int, bytes]]) -> bytes:
    """The bytes with each span replaced; at one place, in the order given."""
    for start, end, new in sorted(changes, key=lambda c: c[:2])[::-1]:
        data = data[:start] + new + data[end:]
    return data


_GROUP = {"grouping": "grouping", "gap_width": "gapWidth", "overlap": "overlap",
          "vary_colors": "varyColors", "hole_size": "holeSize"}  # fmt: skip


# The style parts whose look for a new element Excel was recorded writing (capture
# chart_features): Insert > Chart's own styles for its clustered column (201), bar (216), line
# (227), scatter (240) and pie (251) charts, on each of which Excel writes the look stated
# below, as for a chart without a style part.
_RECORDED_STYLES = frozenset({"201", "216", "227", "240", "251"})


def default_look(style: bytes | None, what: str) -> None:
    """Refuse a new element's look for a chart whose own style part is not one recorded.

    Raises:
        ValueError: The chart's style part is not one Excel was recorded writing ``what`` for.
    """
    if style is None:
        return
    found = ET.fromstring(style).get("id", "")
    if found not in _RECORDED_STYLES:
        raise ValueError(f"{what} for a chart of style {found}: its look is not modeled")


def _line(lum_mod: str, lum_off: str) -> bytes:
    return (b'<c:spPr><a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill><a:schemeClr '
            b'val="tx1"><a:lumMod val="%s"/><a:lumOff val="%s"/></a:schemeClr></a:solidFill>'
            b"<a:round/></a:ln><a:effectLst/></c:spPr>"
            % (lum_mod.encode(), lum_off.encode()))  # fmt: skip


# Excel's gridlines added to a chart of its default style (capture chart_features): a 0.75 pt
# line, tx1 at 15% with an 85% lighter offset for major gridlines, at 5% and 95% for minor ones.
_GRIDLINES = {
    "majorGridlines": b"<c:majorGridlines>" + _line("15000", "85000") + b"</c:majorGridlines>",
    "minorGridlines": b"<c:minorGridlines>" + _line("5000", "95000") + b"</c:minorGridlines>",
}
_AXIS = {"deleted": "delete", "major_gridlines": "majorGridlines",
         "minor_gridlines": "minorGridlines", "kind": "auto"}  # fmt: skip
_SCALE = ("min", "max", "major_unit", "minor_unit", "reversed", "number_format", "log_base",
          "crosses", "major_tick_mark")  # fmt: skip
# what "auto" takes out of an axis: Excel then works the setting out itself
_AUTOMATIC = {"min": ("scaling/min",), "max": ("scaling/max",), "major_unit": ("majorUnit",),
              "minor_unit": ("minorUnit",), "log_base": ("scaling/logBase",),
              "crosses": ("crosses", "crossesAt")}  # fmt: skip


def with_axis(
    data: bytes,
    part: str,
    where: str,
    values: Mapping[str, object],
    *,
    bare: bool = False,
    bare_axes: bool = False,
    ticks: bool = False,
) -> bytes:
    """The part with the axis at ``where`` changed as Excel's Add Chart Element changes it.

    ``deleted``: the axis kept with ``delete`` 1, its line and text properties (``spPr``,
    ``txPr``) gone; ``major_gridlines``, ``minor_gridlines``: the element added in its
    schema place with Excel's look (``bare``, without one), or removed; ``kind``: ``text``
    (``auto`` 0, Format Axis' Text axis) or ``auto`` (capture ``chart_features``, both platforms).
    An axis hidden shows again with ``delete`` 0; with ``ticks``, as the ribbon on Windows does and
    the Mac's object model does not, its major tick marks go from none to outside (capture
    ``axis_missing``). ``bare_axes`` as :func:`read_chart` takes it.

    Raises:
        KeyError: No axis at ``where``, or a value an axis of its kind does not hold.
        ValueError: An axis shown again without line and text properties in a chart with a style
            part (not recorded). Without one Excel gives it none (capture ``axis_missing``).
    """
    _, places = spans(data, part)
    if where not in places or not re.fullmatch(r"chart/plotArea/(?:cat|val|date|ser)Ax(?:\[\d+\])?",
                                               where):  # fmt: skip
        raise KeyError(f"{part}: no axis at {where!r}")
    changes: list[tuple[int, int, bytes]] = []
    for name, value in values.items():
        if name in _SCALE or (name == "kind" and value == "date"):
            continue  # _axis_scale's
        element = _AXIS[name]
        at = places.get(f"{where}/{element}")
        if name == "deleted":
            new = b'<c:delete val="%d"/>' % bool(value)
            changes.append(_put(data, places, where, "delete", new, _AXIS_ORDER))
            looks = [places.get(f"{where}/{e}") for e in ("spPr", "txPr")]
            if value:
                changes += [(*look, b"") for look in looks if look is not None]
            elif None in looks and not bare:
                raise ValueError(f"{part}: an axis shown again without its look: not recorded")
            elif bare and ticks:
                hidden = not bare_axes if at is None else b'"0"' not in data[slice(*at)]
                mark = places.get(f"{where}/majorTickMark")
                if hidden and mark is not None and b'"none"' in data[slice(*mark)]:
                    changes.append((*mark, b'<c:majorTickMark val="out"/>'))
        elif name == "kind":
            if at is None and not re.match(r"chart/plotArea/(?:cat|date)Ax", where):
                raise KeyError(
                    f"{part}: the axis at {where!r} has no auto element (a category axis)"
                )
            new = b'<c:auto val="%d"/>' % (value == "auto")
            changes.append(_put(data, places, where, "auto", new, _AXIS_ORDER))
        elif not value:
            if at is not None:
                changes.append((*at, b""))
        elif at is None:
            new = b"<c:%s/>" % element.encode() if bare else _GRIDLINES[element]
            changes.append(_put(data, places, where, element, new, _AXIS_ORDER))
    return _axis_scale(_spliced(data, changes, _AXIS_ORDER), part, where, values)


_ACROSS = {b"l": b"r", b"r": b"l", b"b": b"t", b"t": b"b"}


def _number(value: object) -> bytes:
    """A bound or unit as Excel writes it: an integer without a decimal point."""
    number = float(value)  # type: ignore[arg-type]
    return (b"%d" % number) if number.is_integer() else repr(number).encode()


def _scaled(
    data: bytes, places: Mapping[str, tuple[int, int]], where: str, element: str, new: bytes
) -> bytes:
    """The part with an element of the axis' ``scaling`` set."""
    return _applied(data, [_put(data, places, f"{where}/scaling", element, new, _SCALING_ORDER)])


def _axis_scale(data: bytes, part: str, where: str, values: Mapping[str, object]) -> bytes:
    """The part with the axis at ``where``'s bounds, units, reverse order or date axis set.

    As Excel writes them (capture ``chart_features``, and for a value axis's order and an order
    set back ``chart_change``, both platforms). ``auto`` takes a setting's element out.
    """
    automatic = [f"{where}/{e}" for name, value in values.items() if value == "auto"
                 for e in _AUTOMATIC.get(name, ())]  # fmt: skip
    _, places = spans(data, part)
    data = _applied(data, [(*places[p], b"") for p in automatic if p in places])
    values = {k: v for k, v in values.items() if v != "auto" or k not in _AUTOMATIC}
    if "log_base" in values:
        if not re.fullmatch(r"chart/plotArea/valAx(?:\[\d+\])?", where):
            raise ValueError(f"{part}: a logarithmic scale for the axis at {where!r}: a value "
                             "axis has one")  # fmt: skip
        _, places = spans(data, part)
        new = b'<c:logBase val="%s"/>' % _number(values["log_base"])
        data = _scaled(data, places, where, "logBase", new)
    for name in ("max", "min"):  # scaling: orientation, max, min
        if name in values:
            _, places = spans(data, part)
            new = b'<c:%s val="%s"/>' % (name.encode(), _number(values[name]))
            data = _scaled(data, places, where, name, new)
    elements = {"major_unit": "majorUnit", "minor_unit": "minorUnit",
                "major_tick_mark": "majorTickMark", "number_format": "numFmt"}  # fmt: skip
    for name, element in elements.items():
        if name not in values:
            continue
        if element.endswith("Unit") and not re.match(r"chart/plotArea/(?:val|date)Ax", where):
            raise KeyError(f"{part}: units on the axis at {where!r}, a category axis")
        if name == "number_format":
            code = escape(str(values[name]), {'"': "&quot;"}).encode()
            new = b'<c:numFmt formatCode="' + code + b'" sourceLinked="0"/>'
        else:
            mark = name == "major_tick_mark"
            said = str(values[name]).encode() if mark else _number(values[name])
            new = b'<c:%s val="%s"/>' % (element.encode(), said)
        _, places = spans(data, part)
        data = _applied(data, [_put(data, places, where, element, new, _AXIS_ORDER)])
    order = b"maxMin" if values.get("reversed") else b"minMax"
    _, places = spans(data, part)
    orient = places.get(f"{where}/scaling/orientation")
    stands = b"minMax" if orient is None else data[slice(*orient)]  # as Excel shows it
    if "reversed" in values and order not in stands:
        new = b'<c:orientation val="%s"/>' % order
        data = _scaled(data, places, where, "orientation", new)
        _, places = spans(data, part)
        crossing = re.search(rb'<c:crossAx val="(\d+)"/>', data[slice(*places[where])])
        for p in places:  # the axis crossing it moves to the other side, as Excel moves it
            if (
                re.fullmatch(r"chart/plotArea/(?:cat|val|date|ser)Ax(?:\[\d+\])?", p)
                and crossing
                and (b'<c:axId val="%s"/>' % crossing[1] in data[slice(*places[p])])
            ):
                pos = places[f"{p}/axPos"]
                side = re.sub(rb'(?<=val=")[lrbt]', lambda m: _ACROSS[m[0]], data[slice(*pos)])
                data = data[: pos[0]] + side + data[pos[1] :]
    if values.get("kind") == "date":
        _, places = spans(data, part)
        if not re.fullmatch(r"chart/plotArea/catAx(?:\[\d+\])?", where):
            raise ValueError(f"{part}: a date axis from the axis at {where!r}: not recorded")
        start, end = places[where]
        axis = data[start:end]
        axis = re.sub(rb"<c:lblAlgn [^>]*/>|<c:noMultiLvlLbl [^>]*/>", b"", axis)
        axis = re.sub(rb'<c:auto val="\d"/>', b'<c:auto val="0"/>', axis)
        axis = re.sub(rb'(<c:lblOffset val="\d+"/>)', rb'\1<c:baseTimeUnit val="days"/>', axis)
        axis = b"<c:dateAx>" + axis[len(b"<c:catAx>") : -len(b"</c:catAx>")] + b"</c:dateAx>"
        data = data[:start] + axis + data[end:]
    return data


# the chart types whose category axis Insert > Chart makes a date axis over dates (capture
# chart_insert_axis, both platforms); a radar chart's stays a text axis in the dates' format
# (chart_insert_more)
_DATED = ("barChart", "lineChart", "areaChart", "stockChart")
# the smallest gaps, in days, from which the base unit is months and years (chart_insert_gaps)
_MONTHS_FROM = 28
_YEARS_FROM = 365


_CODE_TOKEN = re.compile(r'"[^"]*"|\\.|AM/PM|A/P|\[([hms]+)\]|\[[^\]]*\]|([dmyhs]+)', re.I)


def dated(code: str) -> bool:
    """Whether a number format shows a date: a day, month or year in its first section.

    ``m`` is minutes after an hour or before seconds: ``h:mm`` is a time alone (capture
    ``chart_insert_units``, whose times of day make no date axis).
    """
    tokens = [
        (m[1] or m[2]).lower() for m in _CODE_TOKEN.finditer(code.split(";")[0]) if m[1] or m[2]
    ]  # an elapsed [h] counts as an hour
    for k, token in enumerate(tokens):
        if token[0] in "dy":
            return True
        if token[0] == "m":
            after_hour = k > 0 and tokens[k - 1][0] == "h"
            before_seconds = k + 1 < len(tokens) and tokens[k + 1][0] == "s"
            if not (after_hour or before_seconds) or len(token) > 2:
                return True
    return False


def base_unit(serials: Sequence[float]) -> Literal["days", "months", "years"]:
    """The base unit Insert > Chart gives a date axis over these dates.

    By the smallest gap between two of them in whole days, not by where they fall in the month
    or year (captures ``chart_insert_units`` and ``chart_insert_gaps``, both platforms).
    """
    days = sorted({int(s) for s in serials})
    gap = min((b - a for a, b in itertools.pairwise(days)), default=0)
    if gap >= _YEARS_FROM:
        return "years"
    return "months" if gap >= _MONTHS_FROM else "days"


def with_inserted_axis(data: bytes, part: str, where: str) -> bytes:
    """The part with the category axis at ``where`` as Insert > Chart builds it.

    For the categories of the chart's first series (captures ``chart_insert_axis``,
    ``chart_insert_units``, ``chart_insert_gaps`` and ``chart_insert_more``, both platforms).
    No categories: the axis without a number format. Text: a text axis in ``General``. A stock
    chart's date axis over anything but dates becomes a text axis, its major tick marks none
    (capture ``chart_insert_bare``). Numbers in a format that shows a date (:func:`dated`; a
    date-time included), in a bar, line, area or stock chart: a date axis in the categories'
    format, its major tick marks outside, its base unit by the dates (:func:`base_unit`), without
    the text axis's label alignment and multi-level flag. Other numbers, times of day alone, or
    dates in a radar chart: a text axis in the categories' format.

    Raises:
        KeyError: No category or date axis at ``where``, or no series.
    """
    _, places = spans(data, part)
    if where not in places or not re.fullmatch(r"chart/plotArea/(?:cat|date)Ax(?:\[\d+\])?",
                                               where):  # fmt: skip
        raise KeyError(f"{part}: no category or date axis at {where!r}")
    groups = [p for p in places if re.fullmatch(r"chart/plotArea/(\w+?)(?:\[\d+\])?", p)
              and f"{p}/ser" in places]  # fmt: skip
    if not groups:
        raise KeyError(f"{part}: no series whose categories the axis would show")
    group, ser = groups[0], f"{groups[0]}/ser"
    kind = re.sub(r"\[\d+\]$", "", group.rpartition("/")[2])
    start, end = places[where]
    axis = data[start:end]
    was_date = axis.startswith(b"<c:dateAx")
    numbers = places.get(f"{ser}/cat/numRef/numCache")
    text = any(f"{ser}/cat/{t}" in places for t in ("strRef", "multiLvlStrRef", "strLit"))
    if f"{ser}/cat" not in places or not (numbers or text):
        axis = re.sub(rb"<c:numFmt [^>]*/>", b"", axis)
        if was_date:  # a stock chart's date axis without categories: Excel's text axis
            axis = _as_text_axis(axis)
        return data[:start] + axis + data[end:]
    code = "General"
    if numbers is not None and not text:
        held = re.search(rb"<c:formatCode>([^<]*)</c:formatCode>", data[slice(*numbers)])
        code = _unescaped(held[1].decode()) if held else "General"
    fmt = b'<c:numFmt formatCode="%s" sourceLinked="1"/>' % _attr(code)
    as_date = numbers is not None and not text and kind in _DATED and dated(code)
    axis = _axis_child(axis, "numFmt", fmt)
    if as_date and numbers is not None:
        values = re.findall(rb"<c:v>([^<]*)</c:v>", data[slice(*numbers)])
        unit = base_unit([float(v) for v in values])
        axis = re.sub(rb"<c:lblAlgn [^>]*/>|<c:noMultiLvlLbl [^>]*/>", b"", axis)
        axis = re.sub(rb'<c:majorTickMark val="\w+"/>', b'<c:majorTickMark val="out"/>', axis)
        axis = re.sub(rb"<c:baseTimeUnit [^>]*/>", b"", axis)
        unit_xml = rb'\1<c:baseTimeUnit val="%s"/>' % unit.encode()
        axis = re.sub(rb'(<c:lblOffset val="\d+"/>)', unit_xml, axis)
        if not was_date:
            axis = b"<c:dateAx>" + axis[len(b"<c:catAx>") : -len(b"</c:catAx>")] + b"</c:dateAx>"
    elif was_date:  # a stock chart's date axis over text or other numbers: Excel's text axis
        axis = _as_text_axis(axis)
    return data[:start] + axis + data[end:]


def _as_text_axis(axis: bytes) -> bytes:
    """A stock chart's date axis made the text axis Excel's Insert > Chart gives it."""
    axis = re.sub(rb"<c:baseTimeUnit [^>]*/>", b"", axis)
    axis = re.sub(rb'<c:majorTickMark val="\w+"/>', b'<c:majorTickMark val="none"/>', axis)
    axis = re.sub(rb'(<c:lblOffset val="\d+"/>)', rb'<c:lblAlgn val="ctr"/>\1', axis)
    axis = axis.replace(b"</c:dateAx>", b'<c:noMultiLvlLbl val="0"/></c:dateAx>')
    return b"<c:catAx>" + axis[len(b"<c:dateAx>") : -len(b"</c:dateAx>")] + b"</c:catAx>"


def _unescaped(text: str) -> str:
    return (
        text.replace("&quot;", '"').replace("&lt;", "<").replace("&gt;", ">").replace("&amp;", "&")
    )


def _axis_child(axis: bytes, name: str, new: bytes) -> bytes:
    """The axis's bytes with its child ``name`` replaced by ``new``, or ``new`` put in its place."""
    held = re.search(rb"<c:%s(?: [^>]*)?/>" % name.encode(), axis)
    if held is not None:
        return axis[: held.start()] + new + axis[held.end() :]
    _, places = spans(axis, "axis")
    root = next(iter(places))
    return _applied(axis, [_put(axis, places, root, name, new, _AXIS_ORDER)])


_LABELS_BODY = (
    'rot="0" spcFirstLastPara="1" vertOverflow="ellipsis" vert="horz" wrap="square" '
    'lIns="38100" tIns="19050" rIns="38100" bIns="19050" anchor="ctr" anchorCtr="1"'
)
# Excel's data labels added to a chart of its default style (capture chart_features): no fill,
# line or effects; 9 pt text, tx1 at 75% with a 25% lighter offset; leader lines (Office 2013's
# extension) tx1 at 35% with a 65% lighter offset.
_DEFAULT_LABELS = (
    b"<c:dLbls><c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr><c:txPr><a:bodyPr "
    + _LABELS_BODY.encode()
    + b'><a:spAutoFit/></a:bodyPr><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"'
    b' b="0" i="0" u="none" strike="noStrike" kern="1200" baseline="0"><a:solidFill><a:schemeClr '
    b'val="tx1"><a:lumMod val="75000"/><a:lumOff val="25000"/></a:schemeClr></a:solidFill><a:latin '
    b'typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr></a:pPr>'
    b'<a:endParaRPr lang="%(lang)s"/></a:p></c:txPr><c:dLblPos val="%(pos)s"/><c:showLegendKey '
    b'val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent '
    b'val="0"/><c:showBubbleSize val="0"/><c:showLeaderLines val="0"/><c:extLst><c:ext '
    b'uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}" xmlns:c15="http://schemas.microsoft.com/office/'
    b'drawing/2012/chart"><c15:showLeaderLines val="1"/><c15:leaderLines>'
    + _line("35000", "65000")
    + b"</c15:leaderLines></c:ext></c:extLst></c:dLbls>"
)
# A pie chart's labels (capture chart_features): leader lines shown, in the labels themselves
_PIE_LABELS = _DEFAULT_LABELS.replace(
    _DEFAULT_LABELS[
        _DEFAULT_LABELS.index(b"<c:showLeaderLines") : _DEFAULT_LABELS.index(b"</c:dLbls>")
    ],
    b'<c:showLeaderLines val="1"/><c:leaderLines>'
    + _line("35000", "65000")
    + b'</c:leaderLines><c:extLst><c:ext uri="{CE6537A1-D6FC-4f65-9D91-7224C49458BB}" '
    b'xmlns:c15="http://schemas.microsoft.com/office/drawing/2012/chart"/></c:extLst>',
)
# Labels added to a stored chart without a style part (capture ``chart_change``, Windows)
_BARE_LABELS = re.sub(
    rb"<c:txPr>.*?</c:txPr>|<c15:leaderLines>.*?</c15:leaderLines>", b"", _DEFAULT_LABELS
)
# the elements a series' data labels go before, the first of them it holds
_AFTER_LABELS = ("trendline", "errBars", "cat", "val", "xVal", "yVal", "shape", "smooth",
                 "bubbleSize", "bubble3D", "extLst")  # fmt: skip


def with_data_labels(
    data: bytes, part: str, group: str, position: str | None, *, bare: bool = False
) -> bytes:
    """The part with data labels at ``position`` for each series of the group at ``group``.

    As Excel's Add Chart Element > Data Labels does, ``position`` as ``dLblPos`` spells it (``""``:
    Excel's own place, its Show item, which writes none), or
    ``None`` for none. Each series gains Excel's labels showing its values, before its categories;
    the group's own ``dLbls`` gains the position and shows values. ``None`` removes each series'
    labels and shows no values in the group's, keeping its position (capture ``chart_features``). A
    series with labels has their position changed alone; ``bare``, new labels hold no text
    properties and no leader lines' look (capture ``chart_change``, Windows).

    Raises:
        KeyError: No chart group at ``group``.
        ValueError: Labels without a position to change, or bare ones of a pie chart (neither
            recorded).
    """
    root, places = spans(data, part)
    if not _GROUP_PLACE.fullmatch(group) or group not in places:
        raise KeyError(f"{part}: no chart group at {group!r}")
    if f"{group}/dLbls" not in places:  # openpyxl's and XlsxWriter's: as Excel writes one
        none = b"<c:dLbls>" + b"".join(
            b'<c:%s val="0"/>' % n for n in (b"showLegendKey", b"showVal", b"showCatName",
                                             b"showSerName", b"showPercent", b"showBubbleSize")
        ) + b"</c:dLbls>"  # fmt: skip
        data = _applied(data, [_put(data, places, group, "dLbls", none, _GROUP_ORDER)])
        root, places = spans(data, part)
    own = places[f"{group}/dLbls"]
    series = [p for p in places if re.fullmatch(re.escape(group) + r"/ser(?:\[\d+\])?", p)]
    lang_element = root.find(f"{{{C}}}lang")
    lang = (lang_element.get("val", "en-US") if lang_element is not None else "en-US").encode()
    changes: list[tuple[int, int, bytes]] = []
    for ser in series:
        held = places.get(f"{ser}/dLbls")
        if position is None:
            if held is not None:
                changes.append((*held, b""))
            continue
        if held is not None:
            moved = places.get(f"{ser}/dLbls/dLblPos")
            if moved is None:
                raise ValueError(f"{part}: a series' data labels without a position given one: "
                                 "not recorded")  # fmt: skip
            changes.append((*moved, b'<c:dLblPos val="%s"/>' % position.encode()))
            continue
        spot = next(places[f"{ser}/{e}"][0] for e in _AFTER_LABELS if f"{ser}/{e}" in places)
        form = _PIE_LABELS if "/pieChart" in group else _DEFAULT_LABELS
        if bare:
            if "/pieChart" in group:
                raise ValueError(f"{part}: data labels added to a pie chart without a style part: "
                                 "not recorded")  # fmt: skip
            form = _BARE_LABELS
        added = form % {b"lang": lang, b"pos": position.encode()}
        if not position:  # Excel's own place: no dLblPos
            added = added.replace(b'<c:dLblPos val=""/>', b"")
        changes.append((spot, spot, added))
    pos = places.get(f"{group}/dLbls/dLblPos")
    show = places.get(f"{group}/dLbls/showVal")
    if show is None:
        raise KeyError(f"{part}: the group's data labels at {group!r} have no showVal")
    changes.append((*show, b'<c:showVal val="%d"/>' % (position is not None)))
    if position:
        if pos is not None:
            changes.append((*pos, b'<c:dLblPos val="%s"/>' % position.encode()))
        else:
            head = _tag_end(data, own[0])
            changes.append((head, head, b'<c:dLblPos val="%s"/>' % position.encode()))
    for start, end, new in sorted(changes, reverse=True):
        data = data[:start] + new + data[end:]
    return data


def _series_color(data: bytes, places: Mapping[str, tuple[int, int]], ser: str) -> bytes:
    """The series' color: its line's fill, else its marker's."""
    for at in (
        f"{ser}/spPr/a:ln/a:solidFill",
        f"{ser}/marker/spPr/a:solidFill",
        f"{ser}/spPr/a:solidFill",
    ):
        held = places.get(at)
        if held is not None:
            fill = data[slice(*held)]
            return fill[fill.index(b">") + 1 : fill.rindex(b"<")]
    raise ValueError(f"a series at {ser!r} without a line or marker color: not modeled")


def with_series_look(
    data: bytes,
    part: str,
    where: str,
    values: Mapping[str, object],
    *,
    bare: bool = False,
    fresh: bool = True,
    colors: bytes | None = None,
) -> bytes:
    """The part with the series at ``where`` given a marker, smoothing, a line or a color.

    As Excel writes the line and scatter charts of its galleries (capture ``chart_features``).
    ``marker``: ``circle`` (size 5, filled and outlined in the series' color, and the line
    group's ``marker`` 1) or ``none``; ``smooth`` for a scatter series (and its group's
    ``scatterStyle``: ``smoothMarker``, or ``lineMarker``); ``line`` for a scatter series: a
    1.5 pt line in the series' color, or none (Excel's markers-only form). ``bare``, a stored
    chart without a style part: the marker has no color; in a stored chart (not ``fresh``) one
    series' smoothing leaves the group's ``scatterStyle`` (capture ``chart_change``).

    Raises:
        KeyError: No series at ``where``.
        ValueError: A value Excel was not recorded writing for the series' chart type.
    """
    _, places = spans(data, part)
    found = re.fullmatch(r"(chart/plotArea/(\w+)(?:\[\d+\])?)/ser(?:\[\d+\])?", where)
    if found is None or where not in places:
        raise KeyError(f"{part}: no series at {where!r}")
    group, kind = found[1], found[2]
    changes: list[tuple[int, int, bytes]] = []
    for name, value in values.items():
        if name == "color":  # after the others, whose marker or line it colors
            continue
        if name == "marker":
            at = places.get(f"{where}/marker")
            if at is None or kind not in ("lineChart", "scatterChart"):
                raise ValueError(f"{part}: a marker for a series of a {kind}: not recorded")
            look = b""
            if value != "none" and not bare:
                color = _series_color(data, places, where)
                look = (b"<c:spPr><a:solidFill>" + color + b'</a:solidFill><a:ln w="9525">'
                        b"<a:solidFill>" + color + b"</a:solidFill></a:ln><a:effectLst/></c:spPr>"
                        )  # fmt: skip
            marker = (b'<c:marker><c:symbol val="none"/></c:marker>' if value == "none" else
                      b'<c:marker><c:symbol val="circle"/><c:size val="5"/>' + look
                      + b"</c:marker>")  # fmt: skip
            changes.append((*at, marker))
            if kind == "lineChart" and value != "none" and f"{group}/marker" not in places:
                spot = places[f"{group}/smooth"][0] if f"{group}/smooth" in places else None
                if spot is None:
                    raise ValueError(f"{part}: a line group without smooth: not recorded")
                changes.append((spot, spot, b'<c:marker val="1"/>'))
        elif kind != "scatterChart":
            raise ValueError(f"{part}: {name} for a series of a {kind}: not recorded")
        elif name == "smooth":
            at, style = places.get(f"{where}/smooth"), places.get(f"{group}/scatterStyle")
            if at is None or style is None:
                raise ValueError(f"{part}: a scatter series without smooth: not recorded")
            changes.append((*at, b'<c:smooth val="%d"/>' % bool(value)))
            if fresh:
                changes.append((*style, b'<c:scatterStyle val="%s"/>'
                                % (b"smoothMarker" if value else b"lineMarker")))  # fmt: skip
        else:  # line
            at = places.get(f"{where}/spPr/a:ln")
            if at is None:
                raise ValueError(f"{part}: a scatter series without a line element: not recorded")
            line = (
                b'<a:ln w="19050" cap="rnd"><a:solidFill>'
                + _series_color(data, places, where)
                + b"</a:solidFill>"
                if value
                else b'<a:ln w="28575" cap="rnd"><a:noFill/>'
            ) + b"<a:round/></a:ln>"
            changes.append((*at, line))
    data = _applied(data, changes)
    if "color" not in values:
        return data
    shown, lined = values["color"], kind in ("lineChart", "scatterChart")
    _, places = spans(data, part)
    if not bare and not isinstance(shown, bytes) and (lined or kind in ("barChart", "areaChart")):
        number = places.get(f"{where}/idx")  # the style's, written out
        held = re.search(rb'val="(\d+)"', data[slice(*number)]) if number else None
        shown = _color(_palette(colors), int(held[1]) if held else 0)
    if lined:
        return _with_line_color(data, part, where, shown)
    return _applied(data, [_fill_change(data, part, places, where, kind, shown)])


_FILLS = ("noFill", "solidFill", "gradFill", "blipFill", "pattFill", "grpFill")
# a marker's, a line's and shape properties' elements in the schema's order
_MARKER_ORDER = ("symbol", "size", "spPr", "extLst")
_LINE_ORDER = (*(f"a:{f}" for f in _FILLS), "a:prstDash", "a:custDash", "a:round", "a:bevel",
               "a:miter", "a:headEnd", "a:tailEnd")  # fmt: skip
_LOOK_ORDER = ("a:xfrm", "a:custGeom", "a:prstGeom", *(f"a:{f}" for f in _FILLS), "a:ln")


def _with_line_color(data: bytes, part: str, where: str, color: object) -> bytes:
    """The part with the line or scatter series at ``where`` in one color, ``None`` automatic.

    What Excel's automatic color covers (capture ``chart_series_color``): the line, where the
    series draws one, and its markers' fill and border, where it has them. Shape Outline colors
    the line and the markers' border, Shape Fill the markers' fill: both together are written. On
    a scatter chart of markers alone Shape Outline would draw a line too, so there it is the
    Format pane's marker Border and Shape Fill: a line of none (``noFill``) stays so, as markers
    of ``none`` do. A color keeps the element's width, dashes and the rest; the pane's Automatic
    takes a line or a border out whole (``a:ln``), and the fill alone. In a chart with a style
    part Excel writes the automatic color out instead, given here as a color.
    """
    if isinstance(color, bytes) and color.startswith(b"<a:gradFill"):
        raise ValueError(f"{part}: a gradient for a line or its markers: not recorded")
    _, places = spans(data, part)
    symbol = places.get(f"{where}/marker/symbol")
    line = f"{where}/spPr/a:ln"
    parts = [] if f"{line}/a:noFill" in places else [line]
    if symbol is None or b'"none"' not in data[slice(*symbol)]:  # without one, Excel's own markers
        parts += [f"{where}/marker/spPr", f"{where}/marker/spPr/a:ln"]
    if not parts:
        raise ValueError(f"{part}: the series at {where!r} shows neither a line nor markers")
    fill = b"<a:solidFill>" + color + b"</a:solidFill>" if isinstance(color, bytes) else b""
    if not fill:
        held = [places[p] for p in parts if p.endswith("a:ln") and p in places]
        data = _applied(data, [(*span, b"") for span in held])
        parts = [p for p in parts if not p.endswith("a:ln")]
    for at in parts:
        data = _with_fill(data, part, where, at, fill)
    return data


def _with_fill(data: bytes, part: str, where: str, at: str, fill: bytes) -> bytes:
    """The part with the fill of the shape properties or line at ``at`` made ``fill``.

    Elements missing on the way to it are added, but for an empty ``fill``, which takes out the
    one there.
    """
    steps = at[len(where) + 1 :].split("/")
    for k, name in enumerate(steps):
        _, places = spans(data, part)
        parent = "/".join([where, *steps[:k]])
        if f"{parent}/{name}" in places:
            continue
        if not fill:
            return data
        order: Sequence[str] = _LOOK_ORDER
        if not name.startswith("a:"):
            order = _MARKER_ORDER if k else _SERIES_ORDER
        tag = (name if name.startswith("a:") else f"c:{name}").encode()
        data = _applied(data, [_put(data, places, parent, name, b"<%s></%s>" % (tag, tag), order)])
    _, places = spans(data, part)
    held = next((places[p] for f in _FILLS if (p := f"{at}/a:{f}") in places), None)
    if held is not None:
        return _applied(data, [(*held, fill)])
    order = _LINE_ORDER if steps[-1] == "a:ln" else _LOOK_ORDER
    return _applied(data, [_put(data, places, at, "a:solidFill", fill, order)]) if fill else data


def _fill_change(
    data: bytes,
    part: str,
    places: Mapping[str, tuple[int, int]],
    where: str,
    kind: str,
    color: object,
) -> tuple[int, int, bytes]:
    """The series' fill made ``color``, its outline and effects kept.

    ``color`` is a DrawingML color element, or a gradient fill whole (capture
    ``chart_additions``).

    As Excel writes one (capture ``chart_change``, case ``series_color``); ``None`` takes
    the fill out, for Excel's automatic one (capture ``chart_format``); in a chart with a style
    part Excel writes that color out (capture ``chart_fill_auto``), given here as a color.
    """
    if kind not in ("barChart", "areaChart", "pieChart"):
        raise ValueError(f"{part}: a color for a series of a {kind}: not recorded")
    new = color if isinstance(color, bytes) else b""
    if new and not new.startswith(b"<a:gradFill"):
        new = b"<a:solidFill>" + new + b"</a:solidFill>"
    held = next((places[p] for f in _FILLS if (p := f"{where}/spPr/a:{f}") in places), None)
    if held is not None:
        return (*held, new)
    look = places.get(f"{where}/spPr")
    if look is not None and data[look[1] - 2 : look[1]] != b"/>":  # its outline and effects
        head = _tag_end(data, look[0])
        return head, head, new
    after = next((places[p][1] for e in ("tx", "order", "idx") if (p := f"{where}/{e}") in places),
                 _tag_end(data, places[where][0]))  # fmt: skip
    return after, after, b"<c:spPr>" + new + b"</c:spPr>" if new else b""


def without_format(data: bytes, part: str, where: str) -> bytes:
    """The part without the own formatting of the series at ``where``.

    As Excel leaves a series given other cells (capture ``chart_format``): its ``spPr`` goes and
    so does each ``dPt``, its marker, data labels and trendlines stay. A scatter series without a
    line keeps that, written bare.

    Raises:
        KeyError: No series at ``where``.
    """
    _, places = spans(data, part)
    found = re.fullmatch(r"chart/plotArea/(\w+Chart)(?:\[\d+\])?/ser(?:\[\d+\])?", where)
    if found is None or where not in places:
        raise KeyError(f"{part}: no series at {where!r}")
    changes = [(*held, b"") for p, held in places.items()
               if re.fullmatch(re.escape(where) + r"/dPt(?:\[\d+\])?", p)]  # fmt: skip
    look = places.get(f"{where}/spPr")
    if look is not None:
        new = b""
        if found[1] == "scatterChart" and f"{where}/spPr/a:ln/a:noFill" in places:
            new = b'<c:spPr><a:ln w="38100"><a:noFill/></a:ln></c:spPr>'  # whatever its width was
        changes.append((*look, new))
    return _applied(data, changes)


def without_series(data: bytes, part: str, where: str) -> bytes:
    """The part without the series at ``where``, the others' ``order`` renumbered from 0.

    As Excel writes it (capture ``chart_change``): each other series keeps its ``idx``.

    Raises:
        KeyError: No series at ``where``.
        ValueError: The only series of its chart group (what Excel leaves is not recorded).
    """
    _, places = spans(data, part)
    place = re.compile(r"(chart/plotArea/\w+Chart(?:\[\d+\])?)/ser(?:\[\d+\])?")
    found = place.fullmatch(where)
    if found is None or where not in places:
        raise KeyError(f"{part}: no series at {where!r}")
    others = [p for p in places if place.fullmatch(p) and p != where]
    if not any(p.startswith(found[1] + "/ser") for p in others):
        raise ValueError(f"{part}: the only series of {found[1]!r} removed: what Excel leaves is "
                         "not recorded")  # fmt: skip
    changes = [(*places[where], b"")]
    orders = []
    for p in others:
        held = places.get(f"{p}/order")
        if held is not None:
            value = re.search(rb'val="(\d+)"', data[slice(*held)])
            orders.append((int(value[1]) if value else 0, held))
    for k, (_, held) in enumerate(sorted(orders)):
        changes.append((*held, re.sub(rb'val="\d+"', b'val="%d"' % k, data[slice(*held)])))
    return _applied(data, changes)


# a trendline's elements and a series', in the schema's order
_TRENDLINE_ORDER = ("name", "spPr", "trendlineType", "order", "period", "forward", "backward",
                    "intercept", "dispRSqr", "dispEq", "trendlineLbl", "extLst")  # fmt: skip
_SERIES_ORDER = (
    "idx", "order", "tx", "spPr", "invertIfNegative", "pictureOptions", "marker", "explosion",
    "dPt", "dLbls", "trendline", "errBars", "cat", "val", "xVal", "yVal", "shape", "smooth",
    "bubbleSize", "bubble3D", "extLst",
)  # fmt: skip
_SERIES_PLACE = re.compile(r"(chart/plotArea/(\w+Chart)(?:\[\d+\])?)/ser(?:\[\d+\])?")
TRENDLINE_PLACE = re.compile(_SERIES_PLACE.pattern + r"/trendline(?:\[\d+\])?")
# the chart types Excel was recorded giving a trendline and error bars
_FITTED = ("barChart", "lineChart", "scatterChart")
# what each type of trendline takes besides a name
_TRENDLINE_OPTIONS = {
    "linear": ("forward", "backward", "intercept", "disp_r_sqr", "disp_eq"),
    "exp": ("forward", "backward", "intercept", "disp_r_sqr", "disp_eq"),
    "log": ("forward", "backward", "disp_r_sqr", "disp_eq"),
    "poly": ("order", "forward", "backward", "intercept", "disp_r_sqr", "disp_eq"),
    "power": ("forward", "backward", "disp_r_sqr", "disp_eq"),
    "movingAvg": ("period",),
}
_TRENDLINE_ELEMENTS = {"name": "name", "order": "order", "period": "period", "forward": "forward",
                       "backward": "backward", "intercept": "intercept",
                       "disp_r_sqr": "dispRSqr", "disp_eq": "dispEq"}  # fmt: skip


def _fitted_series(
    data: bytes, part: str, places: Mapping[str, tuple[int, int]], where: str, what: str
) -> str:
    """The chart type of the series at ``where``, one that Excel gives ``what``.

    Raises:
        KeyError: No series at ``where``.
        ValueError: A chart type Excel was not recorded giving it.
    """
    found = _SERIES_PLACE.fullmatch(where)
    if found is None or where not in places:
        raise KeyError(f"{part}: no series at {where!r}")
    if found[2] not in _FITTED:
        raise ValueError(f"{part}: {what} for a series of a {found[2]}: not recorded")
    return found[2]


def with_trendline(
    data: bytes,
    part: str,
    where: str,
    values: Mapping[str, object],
    style: bytes | None,
    *,
    bare: bool = False,
) -> tuple[bytes, str]:
    """The part with a trendline added to the series at ``where``, after those it has; its place.

    As Excel writes one (capture ``chart_additions``, both platforms): a dotted 1.5 pt line in the
    series' color (``bare``, without a look), no equation or R-squared unless asked for.
    ``values`` as :func:`with_trendline_set` takes them, ``type`` among them.

    Raises:
        KeyError: No series at ``where``.
        ValueError: A series of a chart type not recorded or of a stacked group, where Excel
            allows none; a value the type does not take.
    """
    _, places = spans(data, part)
    _fitted_series(data, part, places, where, "a trendline")
    group = where.rpartition("/")[0]
    stacked = places.get(f"{group}/grouping")
    if stacked is not None and b"tacked" in data[slice(*stacked)]:
        raise ValueError(f"{part}: a trendline for a series of a stacked group, which Excel "
                         "gives none")  # fmt: skip
    look = b""
    if not bare:
        default_look(style, "a trendline")
        look = (b'<c:spPr><a:ln w="19050" cap="rnd"><a:solidFill>'
                + _series_color(data, places, where)
                + b'</a:solidFill><a:prstDash val="sysDot"/></a:ln><a:effectLst/></c:spPr>'
                )  # fmt: skip
    new = (b"<c:trendline>" + look + b'<c:trendlineType val="linear"/><c:dispRSqr val="0"/>'
           b'<c:dispEq val="0"/></c:trendline>')  # fmt: skip
    held = [p for p in places if re.fullmatch(re.escape(where) + r"/trendline(?:\[\d+\])?", p)]
    if held:
        spot = max(places[p][1] for p in held)
        change = (spot, spot, new)
    else:
        change = _put(data, places, where, "trendline", new, _SERIES_ORDER)
    place = f"{where}/trendline" + (f"[{len(held)}]" if held else "")
    return with_trendline_set(_applied(data, [change]), part, place, values, bare=bare), place


def with_trendline_set(
    data: bytes, part: str, where: str, values: Mapping[str, object], *, bare: bool = False
) -> bytes:
    """The part with the trendline at ``where`` given ``values``, by the setter's names.

    ``type`` changed takes out the order or period the new one does not have; ``"auto"`` takes a
    name or an intercept out, 0 a forecast. With an equation or R-squared shown it has a label,
    in Excel's look unless ``bare``; with neither, none (capture ``chart_additions``).

    Raises:
        KeyError: No trendline at ``where``.
        ValueError: A value its type does not take, or one out of Excel's bounds.
    """
    root, places = spans(data, part)
    if not TRENDLINE_PLACE.fullmatch(where) or where not in places:
        raise KeyError(f"{part}: no trendline at {where!r}")
    held = places.get(f"{where}/trendlineType")
    said = re.search(rb'val="(\w+)"', data[slice(*held)]) if held is not None else None
    kind = str(values.get("type") or (said[1].decode() if said is not None else "linear"))
    if kind not in _TRENDLINE_OPTIONS:
        raise ValueError(f"a trendline's type is one of {', '.join(_TRENDLINE_OPTIONS)}: {kind!r}")
    takes = ("name", *_TRENDLINE_OPTIONS[kind])
    given = {k: v for k, v in values.items() if v is not None and k != "type"}
    for name, value in given.items():
        if name not in takes and value is not False and value != "auto":
            raise ValueError(f"a trendline of type {kind} takes no {name}")
    new: dict[str, bytes] = {"trendlineType": b'<c:trendlineType val="%s"/>' % kind.encode()}
    for name, element in _TRENDLINE_ELEMENTS.items():
        value = given.get(name)
        if name in ("disp_r_sqr", "disp_eq"):
            if value is not None or name not in takes:
                new[element] = b'<c:%s val="%d"/>' % (element.encode(), bool(value))
        elif value == "auto" or name not in takes or (name.endswith("ward") and value == 0):
            new[element] = b""
        elif name == "name" and value is not None:
            new[element] = b"<c:name>" + escape(str(value)).encode() + b"</c:name>"
        elif name in ("order", "period"):
            low, high = (2, 6) if name == "order" else (2, 255)
            if value is None and f"{where}/{element}" in places:
                continue
            number = 2 if value is None else value
            if not isinstance(number, int) or not low <= number <= high:
                raise ValueError(f"a trendline's {name} is from {low} to {high}: {number!r}")
            new[element] = b'<c:%s val="%d"/>' % (element.encode(), number)
        elif value is not None:
            real = float(value)  # type: ignore[arg-type]
            if real != real or abs(real) == float("inf") or (name != "intercept" and real < 0):
                raise ValueError(f"a trendline's {name}: {value!r}")
            new[element] = b'<c:%s val="%s"/>' % (element.encode(), _number(real))
    changes = [_put(data, places, where, e, x, _TRENDLINE_ORDER) for e, x in new.items()]
    data = _spliced(data, changes, _TRENDLINE_ORDER)
    _, places = spans(data, part)
    label = places.get(f"{where}/trendlineLbl")
    shown = any(
        re.search(rb'val="(?:1|true)"', data[slice(*places[p])])
        for e in ("dispRSqr", "dispEq") if (p := f"{where}/{e}") in places
    )  # fmt: skip
    if not shown and label is not None:
        return _applied(data, [(*label, b"")])
    if shown and label is None:
        lang = _lang(root).encode()
        look = b"" if bare else _TRENDLINE_LABEL % {b"lang": lang}
        made = (b'<c:trendlineLbl><c:numFmt formatCode="General" sourceLinked="0"/>' + look
                + b"</c:trendlineLbl>")  # fmt: skip
        return _applied(data, [_put(data, places, where, "trendlineLbl", made, _TRENDLINE_ORDER)])
    return data


_TRENDLINE_LABEL = (
    b"<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln><a:effectLst/></c:spPr><c:txPr>"
    b'<a:bodyPr rot="0" spcFirstLastPara="1" vertOverflow="ellipsis" vert="horz" wrap="square" '
    b'anchor="ctr" anchorCtr="1"/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900" b="0" i="0" '
    b'u="none" strike="noStrike" kern="1200" baseline="0"><a:solidFill><a:schemeClr val="tx1">'
    b'<a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr></a:solidFill>'
    b'<a:latin typeface="+mn-lt"/><a:ea typeface="+mn-ea"/><a:cs typeface="+mn-cs"/></a:defRPr>'
    b'</a:pPr><a:endParaRPr lang="%(lang)s"/></a:p></c:txPr>'
)
_ERROR_LOOK = (
    b'<c:spPr><a:noFill/><a:ln w="9525" cap="flat" cmpd="sng" algn="ctr"><a:solidFill>'
    b'<a:schemeClr val="tx1"><a:lumMod val="65000"/><a:lumOff val="35000"/></a:schemeClr>'
    b"</a:solidFill><a:round/></a:ln><a:effectLst/></c:spPr>"
)


@dataclass(frozen=True)
class ErrorBarsChange:
    """Error bars in one direction, checked against the series when written."""

    err_val_type: str | None
    err_dir: str | None = None
    err_bar_type: str = "both"
    val: float | None = None
    plus: DataChange | None = None
    minus: DataChange | None = None
    no_end_cap: bool = False


def with_error_bars(
    data: bytes,
    part: str,
    where: str,
    change: ErrorBarsChange,
    style: bytes | None,
    *,
    bare: bool = False,
) -> bytes:
    """The part with the series at ``where`` given error bars in one direction, or rid of them.

    As Excel writes them (capture ``chart_additions``, both platforms): ``errDir`` for a line
    (``y``) or scatter series, none for a bar or column's; the look kept of those it had in that
    direction, else Excel's (``bare``, none). ``x`` comes before ``y``.

    Raises:
        KeyError: No series at ``where``.
        ValueError: A series of a chart type not recorded, or a direction it does not have.
    """
    _, places = spans(data, part)
    kind = _fitted_series(data, part, places, where, "error bars")
    way = change.err_dir
    if kind == "scatterChart":
        if way is None:
            raise ValueError("a scatter series has error bars in two directions: give err_dir, "
                             "x or y")  # fmt: skip
    elif way == "x":
        raise ValueError(f"{part}: error bars along x for a series of a {kind}, which has none")
    held = {}
    for p in places:
        if re.fullmatch(re.escape(where) + r"/errBars(?:\[\d+\])?", p):
            side = places.get(f"{p}/errDir")
            held["x" if side is not None and b'"x"' in data[slice(*side)] else "y"] = p
    mine = held.get(way or "y")
    if change.err_val_type is None:
        return data if mine is None else _applied(data, [(*places[mine], b"")])
    look = b""
    if mine is not None:
        kept = places.get(f"{mine}/spPr")
        look = data[slice(*kept)] if kept is not None else b""
    elif not bare:
        default_look(style, "error bars")
        look = _ERROR_LOOK
    said = b"" if kind == "barChart" else b'<c:errDir val="%s"/>' % (way or "y").encode()
    said += (b'<c:errBarType val="%s"/><c:errValType val="%s"/><c:noEndCap val="%d"/>'
             % (change.err_bar_type.encode(), change.err_val_type.encode(), change.no_end_cap)
             )  # fmt: skip
    for name, amount in (("plus", change.plus), ("minus", change.minus)):
        if amount is not None:
            assert amount.cache is not None or amount.reference is not None
            literal = amount.type == "numLit"
            points = cache_xml(amount.cache, b"c:", literal) if amount.cache is not None else b""
            if not literal:
                text = escape(amount.reference or "").encode()
                points = b"<c:numRef><c:f>" + text + b"</c:f>" + points + b"</c:numRef>"
            said += b"<c:%s>%s</c:%s>" % (name.encode(), points, name.encode())
    if change.val is not None:
        said += b'<c:val val="%s"/>' % _number(change.val)
    new = b"<c:errBars>" + said + look + b"</c:errBars>"
    other = held.get("y" if way == "x" else "x")
    if mine is not None:
        place = (*places[mine], new)
    elif other is not None:  # x first, as Excel writes the two
        spot = places[other][0 if way == "x" else 1]
        place = (spot, spot, new)
    else:
        place = _put(data, places, where, "errBars", new, _SERIES_ORDER)
    return _applied(data, [place])


_GROUP_PLACE = re.compile(r"chart/plotArea/(\w+Chart)(?:\[\d+\])?")


# the elements of an axis, its scaling and a chart group, in the schema's order
_AXIS_ORDER = (
    "axId", "scaling", "delete", "axPos", "majorGridlines", "minorGridlines", "title", "numFmt",
    "majorTickMark", "minorTickMark", "tickLblPos", "spPr", "txPr", "crossAx", "crosses",
    "crossesAt", "crossBetween", "auto", "lblAlgn", "lblOffset", "baseTimeUnit", "majorUnit",
    "majorTimeUnit", "minorUnit", "minorTimeUnit", "dispUnits", "tickLblSkip", "tickMarkSkip",
    "noMultiLvlLbl", "extLst",
)  # fmt: skip
_CHART_ORDER = ("title", "autoTitleDeleted", "pivotFmts", "view3D", "floor", "sideWall", "backWall",
                "plotArea", "legend", "plotVisOnly", "dispBlanksAs", "extLst")  # fmt: skip
_SCALING_ORDER = ("logBase", "orientation", "max", "min", "extLst")
_GROUP_ORDER = (
    "barDir", "scatterStyle", "radarStyle", "wireframe", "grouping", "varyColors", "ser", "dLbls",
    "gapWidth", "gapDepth", "overlap", "shape", "serLines", "dropLines", "hiLowLines",
    "upDownBars", "marker", "smooth", "firstSliceAng", "holeSize", "axId", "extLst",
)  # fmt: skip


def _put(
    data: bytes,
    places: Mapping[str, tuple[int, int]],
    parent: str,
    element: str,
    new: bytes,
    order: Sequence[str],
) -> tuple[int, int, bytes]:
    """The change that gives ``parent`` its ``element``: the one it holds replaced, or a new one.

    A new one, as openpyxl and XlsxWriter leave many out, goes in its place in the schema's order.
    """
    held = places.get(f"{parent}/{element}")
    if held is not None:
        return (*held, new)
    before = {f"{parent}/{e}" for e in order[: order.index(element)]}
    ends = [end for p, (_, end) in places.items() if re.sub(r"\[\d+\]$", "", p) in before]
    start, end = places[parent]
    head = _tag_end(data, start)
    if head == end:  # <c:scaling/>
        name = data[start + 1 : end - 2].split()[0]
        return end - 2, end, b">" + new + b"</" + name + b">"
    spot = max(ends, default=head)
    return spot, spot, new


def _spliced(data: bytes, changes: Iterable[tuple[int, int, bytes]], order: Sequence[str]) -> bytes:
    """The changes applied, elements put at one place in the schema's order."""

    def rank(change: tuple[int, int, bytes]) -> tuple[int, int, int]:
        named = re.match(rb"<c:(\w+)", change[2])
        name = named[1].decode() if named is not None else ""
        return change[0], change[1], order.index(name) if name in order else len(order)

    for start, end, new in sorted(changes, key=rank, reverse=True):
        data = data[:start] + new + data[end:]
    return data


def _groups(places: Mapping[str, tuple[int, int]]) -> list[str]:
    return sorted((p for p in places if _GROUP_PLACE.fullmatch(p)), key=lambda p: places[p][0])


def _axis_ids(data: bytes, start: int, end: int) -> list[bytes]:
    return re.findall(rb'<c:axId val="(\d+)"/>', data[start:end])


def with_line_group(data: bytes, part: str, secondary: bool) -> tuple[bytes, str]:
    """The part with an empty line chart group added after its groups, and its place.

    As Excel's Change Chart Type > Combo writes a column chart's second series made a line
    (capture ``chart_features``, Windows): ``grouping`` standard, no varied colors, its own
    data labels showing nothing, markers shown, no smoothing; the first group's axes, or on
    the secondary axis new ones after the chart's: a value axis on the right crossing at the
    maximum, its line and text as the primary value axis', and a deleted category axis. Each
    bar group loses its ``overlap``.

    Raises:
        ValueError: A chart without a bar group and its two axes (not recorded).
    """
    _, places = spans(data, part)
    groups = _groups(places)
    bars = [g for g in groups if g.startswith("chart/plotArea/barChart")]
    cat, val = places.get("chart/plotArea/catAx"), places.get("chart/plotArea/valAx")
    if not bars or cat is None or val is None:
        raise ValueError(f"{part}: a line group beside other than a bar chart: not recorded")
    ids = _axis_ids(data, *places[bars[0]])
    changes: list[tuple[int, int, bytes]] = []
    axes = b""
    if secondary:
        top = max(int(v) for v in re.findall(rb'<c:axId val="(\d+)"/>', data))
        new_cat, new_val = b"%d" % (top + 1), b"%d" % (top + 2)
        held = [places.get(f"chart/plotArea/valAx/{e}") for e in ("spPr", "txPr")]
        look = b"".join(data[slice(*h)] for h in held if h is not None)
        axes = (b'<c:valAx><c:axId val="' + new_val + b'"/><c:scaling><c:orientation val="minMax"/>'
                b'</c:scaling><c:delete val="0"/><c:axPos val="r"/><c:numFmt formatCode="General" '
                b'sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/>'
                b'<c:tickLblPos val="nextTo"/>' + look + b'<c:crossAx val="' + new_cat + b'"/>'
                b'<c:crosses val="max"/><c:crossBetween val="between"/></c:valAx>'
                b'<c:catAx><c:axId val="' + new_cat + b'"/><c:scaling><c:orientation val="minMax"/>'
                b'</c:scaling><c:delete val="1"/><c:axPos val="b"/><c:numFmt formatCode="General" '
                b'sourceLinked="1"/><c:majorTickMark val="out"/><c:minorTickMark val="none"/>'
                b'<c:tickLblPos val="nextTo"/><c:crossAx val="' + new_val + b'"/><c:auto val="1"/>'
                b'<c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/>'
                b"</c:catAx>")  # fmt: skip
        ids = [new_cat, new_val]
        axis = re.compile(r"chart/plotArea/(?:cat|val|date|ser)Ax(?:\[\d+\])?")
        last = max(e for p, (_, e) in places.items() if axis.fullmatch(p))
        changes.append((last, last, axes))
    group = (b'<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/><c:dLbls>'
             b'<c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/>'
             b'<c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/>'
             b'</c:dLbls><c:marker val="1"/><c:smooth val="0"/>'
             + b"".join(b'<c:axId val="%s"/>' % i for i in ids) + b"</c:lineChart>")  # fmt: skip
    end = places[groups[-1]][1]
    changes.append((end, end, group))
    for bar in bars:
        overlap = places.get(f"{bar}/overlap")
        if overlap is not None:
            changes.append((*overlap, b""))
    for start, stop, new in sorted(changes, reverse=True):
        data = data[:start] + new + data[stop:]
    lines = [g for g in _groups(spans(data, part)[1]) if g.startswith("chart/plotArea/lineChart")]
    return data, lines[-1]


def with_series_moved(data: bytes, part: str, where: str, group: str) -> tuple[bytes, str]:
    """The part with the bar series at ``where`` moved last into the line group at ``group``.

    As Excel's Change Chart Type > Combo writes it (capture ``chart_features``, Windows): its
    ``idx``, ``order``, name and data kept; its fill made a 2.25 pt round line in its color,
    no markers, ``invertIfNegative`` gone and smoothing off after its values.

    Raises:
        KeyError: No series at ``where`` or line group at ``group``.
        ValueError: A series of another chart type than a bar chart (not recorded).
    """
    _, places = spans(data, part)
    bar_series = re.compile(r"chart/plotArea/barChart(?:\[\d+\])?/ser(?:\[\d+\])?")
    if where not in places or not bar_series.fullmatch(where):
        raise ValueError(f"{part}: moving the series at {where!r}: recorded for a bar series only")
    if group not in places or not re.fullmatch(r"chart/plotArea/lineChart(?:\[\d+\])?", group):
        raise KeyError(f"{part}: no line group at {group!r}")
    color = _series_color(data, places, where)
    names = ("idx", "order", "tx", "cat", "val", "extLst")
    inner = {n: data[slice(*places[f"{where}/{n}"])] for n in names if f"{where}/{n}" in places}
    moved = (inner["idx"] + inner["order"] + inner.get("tx", b"")
             + b'<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill>' + color
             + b"</a:solidFill><a:round/></a:ln><a:effectLst/></c:spPr>"
             b'<c:marker><c:symbol val="none"/></c:marker>' + inner.get("cat", b"")
             + inner.get("val", b"") + b'<c:smooth val="0"/>'
             + inner.get("extLst", b""))  # fmt: skip
    moved = b"<c:ser>" + moved + b"</c:ser>"
    series = [p for p in places if re.fullmatch(re.escape(group) + r"/ser(?:\[\d+\])?", p)]
    spot = (max(places[p][1] for p in series) if series
            else places[f"{group}/varyColors"][1])  # fmt: skip
    removed = places[where]
    if spot > removed[0]:
        data = data[:spot] + moved + data[spot:]
        data = data[: removed[0]] + data[removed[1] :]
    else:
        data = data[: removed[0]] + data[removed[1] :]
        data = data[:spot] + moved + data[spot:]
    count = len(series)
    return data, f"{group}/ser" if count == 0 else f"{group}/ser[{count}]"


def with_varied_points(
    data: bytes, part: str, group: str, colors: bytes | None, *, bare: bool = False
) -> bytes:
    """The part with the one series of the bar group at ``group`` colored by point.

    As Excel's Vary colors by point writes it (capture ``chart_features``): the series' own look
    gone, a ``dPt`` for each point of its values' cache holding that look in the color the colors
    part (or Excel's defaults) gives the point. A group of another type, of several series or of a
    series with points of its own is left as it is. ``bare``, a stored chart without a style part:
    the look goes and no points are written (capture ``chart_change``, case ``vary_colors``).

    Raises:
        ValueError: The series' values have no cache to count the points of.
    """
    _, places = spans(data, part)
    ser = f"{group}/ser"
    look = places.get(f"{ser}/spPr")
    invert = places.get(f"{ser}/invertIfNegative")
    if ("/barChart" not in group or f"{ser}[1]" in places or f"{ser}/dPt" in places
            or look is None or invert is None):  # fmt: skip
        return data
    if bare:
        return data[: look[0]] + data[look[1] :]
    count = places.get(f"{ser}/val/numRef/numCache/ptCount")
    if count is None:
        raise ValueError(f"{part}: colors varied by point for values without a cache")
    points = int(re.findall(rb'val="(\d+)"', data[slice(*count)])[0])
    old, palette = _series_color(data, places, ser), _palette(colors)
    sp = data[slice(*look)]
    made = b"".join(
        b'<c:dPt><c:idx val="%d"/><c:invertIfNegative val="0"/><c:bubble3D val="0"/>' % k
        + sp.replace(old, _color(palette, k)) + b"</c:dPt>" for k in range(points))  # fmt: skip
    data = data[: invert[1]] + made + data[invert[1] :]
    return data[: look[0]] + data[look[1] :]


def without(data: bytes, part: str, where: str) -> bytes:
    """The part without the element at ``where``.

    Raises:
        KeyError: No element at ``where``.
    """
    _, places = spans(data, part)
    held = places.get(where)
    if held is None:
        raise KeyError(f"{part}: nothing at {where!r} to remove")
    return data[: held[0]] + data[held[1] :]


def with_general_axes(data: bytes, part: str) -> bytes:
    """The part with each axis whose number format is its source's in ``General``.

    As Excel writes it once the series hold literals, which have no format (capture
    ``pivot_chart_unlink``).
    """
    _, places = spans(data, part)
    changes = []
    for place, (start, end) in places.items():
        if re.fullmatch(r"chart/plotArea/(?:cat|val|date|ser)Ax(?:\[\d+\])?/numFmt", place):
            held = data[start:end]
            if re.search(rb'sourceLinked="(?:1|true)"', held):
                new = re.sub(rb'formatCode="[^"]*"', b'formatCode="General"', held)
                changes.append((start, end, new))
    return _applied(data, changes)


def with_pivot_source(data: bytes, part: str, name: str) -> bytes:
    """The part with its ``c:pivotSource``'s name set to ``name``.

    Raises:
        KeyError: A chart without a pivot source.
    """
    _, places = spans(data, part)
    held = places.get("pivotSource/name")
    if held is None:
        raise KeyError(f"{part}: no pivotSource: not a pivot chart")
    return data[: held[0]] + b"<c:name>" + escape(name).encode() + b"</c:name>" + data[held[1] :]


def pivot_format_ids(data: bytes, part: str) -> tuple[int, list[int]]:
    """A pivot chart's number in its table (``fmtId``) and its pivot formats' (``idx``)."""
    _, places = spans(data, part)

    def number(place: str) -> int:
        held = re.search(rb'val="(\d+)"', data[slice(*places[place])]) if place in places else None
        return int(held[1]) if held is not None else 0

    return number("pivotSource/fmtId"), [
        number(p) for p in places if re.fullmatch(r"chart/pivotFmts/pivotFmt(?:\[\d+\])?/idx", p)
    ]


def with_pivot_formats(
    data: bytes, part: str, added: Mapping[int, int], *, whole: bool = True
) -> bytes:
    """The part with its pivot formats (``pivotFmts``) copied under new numbers, after the others.

    ``added``: each format's number to its copy's. Not ``whole``: the copy's marker alone.
    """
    _, places = spans(data, part)
    held = {}
    for p in places:
        m = re.fullmatch(r"(chart/pivotFmts/pivotFmt(?:\[\d+\])?)/idx", p)
        if m is not None and (n := re.search(rb'val="(\d+)"', data[slice(*places[p])])):
            held[int(n[1])] = m[1]
    new = b""
    for old, number in sorted(added.items(), key=lambda x: x[1]):
        idx = b'<c:idx val="%d"/>' % number
        place = held.get(old)
        if place is None:
            new += b"<c:pivotFmt>" + idx + b"</c:pivotFmt>"
        elif whole:
            start, end = places[place]
            at, stop = places[f"{place}/idx"]
            new += data[start:at] + idx + data[stop:end]
        else:
            marker = places.get(f"{place}/marker")
            look = data[slice(*marker)] if marker is not None else b""
            new += b"<c:pivotFmt>" + idx + look + b"</c:pivotFmt>"
    if not new:
        return data
    if "chart/pivotFmts" in places:
        close = places["chart/pivotFmts"][1] - len(b"</c:pivotFmts>")
        return data[:close] + new + data[close:]
    spot = places["chart/plotArea"][0]
    return data[:spot] + b"<c:pivotFmts>" + new + b"</c:pivotFmts>" + data[spot:]


def as_pivot_copy(data: bytes, part: str, number: int, added: Mapping[int, int]) -> bytes:
    """A pivot chart's part as Excel writes its copy (capture ``pivot_chart_moved``).

    Its number in the table and its formats' copies; and a ``style`` beside its ``c14:style``.
    """
    data = with_pivot_formats(data, part, added)
    _, places = spans(data, part)
    changes = []
    held = places.get("pivotSource/fmtId")
    if held is not None:
        changes.append((*held, b'<c:fmtId val="%d"/>' % number))
    style = places.get("style")
    if style is not None:
        own = data[slice(*style)]
        n = re.search(rb'val="(\d+)"', own)
        if n is not None:
            changes.append((*style, _STYLE_BOTH % {b"new": b"%d" % (100 + int(n[1])), b"old": own}))
    return _applied(data, changes)


_STYLE_BOTH = (
    b'<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
    b'<mc:Choice Requires="c14" '
    b'xmlns:c14="http://schemas.microsoft.com/office/drawing/2007/8/2/chart">'
    b'<c14:style val="%(new)s"/></mc:Choice><mc:Fallback>%(old)s</mc:Fallback>'
    b"</mc:AlternateContent>"
)


def with_group(data: bytes, part: str, where: str, values: Mapping[str, str]) -> bytes:
    """The part with the chart group at ``where`` given ``values``, each element as stored.

    ``values`` are its child elements' ``val``, by the setter's names (capture
    ``chart_features``); an ``overlap`` the group lacks goes after its gap width, as Excel
    writes a stacked bar chart's.

    Raises:
        KeyError: No group at ``where``, or a setting its chart type does not have.
    """
    _, places = spans(data, part)
    changes = []
    for name, value in values.items():
        element = _GROUP[name]
        at = places.get(f"{where}/{element}")
        new = b'<c:%s val="%s"/>' % (element.encode(), value.encode())
        if where not in places or (at is None and (
            (element in ("gapWidth", "overlap") and "/bar" not in where) or element == "grouping"
        )) or (element == "holeSize" and "/doughnutChart" not in where):  # fmt: skip
            raise KeyError(f"{part}: no {element} in the chart group at {where!r}")
        changes.append(_put(data, places, where, element, new, _GROUP_ORDER))
    if values.get("grouping") == "percentStacked":  # Excel shows the value axis in percent
        axes = [p for p in places if re.fullmatch(r"chart/plotArea/valAx(?:\[\d+\])?", p)]
        fmt = places.get("chart/plotArea/valAx/numFmt")
        if len(axes) != 1:
            raise ValueError(f"{part}: a 100% stacked group beside other value axes: not recorded")
        old = b'<c:numFmt formatCode="General" sourceLinked="1"/>'
        old = data[slice(*fmt)] if fmt is not None else old
        new = re.sub(rb'formatCode="[^"]*"', b'formatCode="0%"', old, count=1)
        changes.append(_put(data, places, axes[0], "numFmt", new, _AXIS_ORDER))
    return _spliced(data, changes, _GROUP_ORDER)
