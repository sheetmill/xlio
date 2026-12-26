"""Excel's default chart parts for Insert > Chart (``xlio.chart_template``).

Shipped in ``xlio/data/chartTemplates/<kind>/chart.xml``, each byte for byte as Excel for Windows
saved it after inserting the chart by the Insert tab (capture ``chart_template`` for the column,
bar, line, pie and scatter charts, capture ``chart_kinds`` for the area, doughnut, radar and stock
charts); their origin is in ``NOTICE``. Excel also writes a style and a colors part for the chart;
xlio ships neither. They are Microsoft's own authored style definitions, substantial ones: Excel
opens the column, bar, line, pie and scatter charts without them and draws them alike (capture
``chart_add``); the other four are not recorded so.
"""

from __future__ import annotations

import importlib.resources
from typing import Literal

ChartKind = Literal[
    "barChart",
    "lineChart",
    "pieChart",
    "scatterChart",
    "areaChart",
    "doughnutChart",
    "radarChart",
    "stockChart",
]
_KINDS = ("barChart", "lineChart", "pieChart", "scatterChart", "areaChart", "doughnutChart",
          "radarChart", "stockChart")  # fmt: skip


def _read(folder: str) -> bytes:
    root = importlib.resources.files("xlio").joinpath("data", "chartTemplates", folder)
    return root.joinpath("chart.xml").read_bytes()


def chart_template(kind: ChartKind, *, bar_dir: Literal["col", "bar"] = "col") -> bytes:
    """Excel's chart part for a chart it inserts by Insert > Chart, the first of the kind's gallery.

    As Excel for Windows saves a chart inserted by the Insert tab over a header row and three
    rows (capture ``chart_template``; Excel for Mac writes the same part but for its random
    ids): a column or bar chart (``barChart``, ``bar_dir`` as ``barDir`` stores it) clustered, a
    line chart, a pie chart, a scatter chart with markers, an area chart, a doughnut, a radar
    chart and a stock chart of high, low and close (capture ``chart_kinds``). A doughnut's hole
    is 75 as inserted; a pie given the doughnut type has 50 on both platforms, the rest alike
    (capture ``chart_kind_changes``), and the Mac's menu makes its doughnut so. Its series reads
    that range (``Data!$A$1:$B$4``; a scatter chart ``Data!$C$1:$D$4``; a stock chart's three
    series a date column and three of numbers, ``Data!$F$1:$I$5``) and holds its values in its
    caches: set them for the chart's own data through :meth:`xlio.edit.Package.chart`, after
    ``sheet.add_chart(xlio.chart_template("barChart"), box=box)``. Excel writes a style and a
    colors part with such a chart; xlio writes neither, a departure from Insert > Chart. They
    are Microsoft's own authored style definitions, substantial ones. Excel opens a
    column, bar, line, pie or scatter chart without them, draws it alike and writes neither when
    it saves the workbook (capture ``chart_add``, both platforms); the area, doughnut, radar and
    stock charts are not recorded so. The series lines a stock chart and a scatter chart hide
    take, when :meth:`xlio.edit.Sheet.add_chart` writes the chart, the width Excel gives them in
    that workbook, which follows its theme version (capture ``chart_theme_version``, both
    platforms): this part holds Excel's for version 124226.

    Args:
        kind: The chart type's element, as the file names it.
        bar_dir: For ``barChart``, ``col`` (Insert > Chart's Column) or ``bar``.

    Raises:
        ValueError: Another kind, another ``bar_dir``, or ``bar`` for a kind that is no
            ``barChart``.
    """
    if kind not in _KINDS:
        raise ValueError(f"a chart template's kind is one of {', '.join(_KINDS)}: {kind!r}")
    if bar_dir not in ("col", "bar"):
        raise ValueError(f"bar_dir is col or bar: {bar_dir!r}")
    if kind != "barChart" and bar_dir != "col":
        raise ValueError(f"bar_dir is a barChart's, not a {kind}'s")
    return _read(f"barChart_{bar_dir}" if kind == "barChart" else kind)
