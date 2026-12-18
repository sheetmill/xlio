"""Excel's default chart parts for Insert > Chart (``xlio.chart_template``).

Shipped in ``xlio/data/chartTemplates/<kind>/``, each chart part byte for byte as Excel for
Windows saved it after inserting the chart by the Insert tab (capture ``chart_template``); their
origin is in ``NOTICE``. Excel's style and colors parts are not shipped.
"""

from __future__ import annotations

import functools
import importlib.resources
from typing import Literal, NamedTuple

ChartKind = Literal["barChart", "lineChart", "pieChart", "scatterChart"]
_KINDS = ("barChart", "lineChart", "pieChart", "scatterChart")


class ChartTemplate(NamedTuple):
    """A new chart's parts as Excel writes them, for :meth:`xlio.edit.Sheet.add_chart`.

    Attributes:
        chart: The chart part (``c:chartSpace``).
        style: Its style part: ``None``, Excel's is not shipped.
        colors: Its colors part: ``None``, Excel's is not shipped.
    """

    chart: bytes
    style: bytes | None = None
    colors: bytes | None = None


@functools.cache
def _read(folder: str) -> ChartTemplate:
    root = importlib.resources.files("xlio").joinpath("data", "chartTemplates", folder)
    return ChartTemplate(root.joinpath("chart.xml").read_bytes())


def chart_template(kind: ChartKind, *, bar_dir: Literal["col", "bar"] = "col") -> ChartTemplate:
    """Excel's parts for a chart it inserts by Insert > Chart, the first of the kind's gallery.

    The chart part as Excel for Windows saves a chart inserted
    by the Insert tab over a header row and three rows (capture ``chart_template``): a column or
    bar chart (``barChart``, ``bar_dir`` as ``barDir`` stores it) clustered, a line chart, a pie
    chart, a scatter chart with markers. Its series reads that range (``Data!$A$1:$B$4``; a
    scatter chart ``Data!$D$1:$E$4``) and holds its values in its caches: set them for the
    chart's own data through :meth:`xlio.edit.Package.chart`, after
    ``sheet.add_chart(t.chart, box=box)``.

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
