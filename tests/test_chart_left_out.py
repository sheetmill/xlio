"""A chart's settings its part leaves out or writes without a value, read as Excel shows them, and
a legend over the plot area (captures ``chart_left_out``, ``chart_bare_values`` and
``chart_legend_overlay``, both platforms)."""

from __future__ import annotations

import io
import re

import pytest
from capture import chart_bare_values, chart_legend_overlay
from capture import chart_left_out as suite

import xlio
from tests.test_pivot_refresh import CAPTURES, _rows

pytest.importorskip("openpyxl")
pytest.importorskip("xlsxwriter")
FOLDERS = ("windows", "")
_REFUSED = [c for c in suite.CASES if c.endswith("_scatter_none")]
SUITES = {m.SUITE: m for m in (suite, chart_bare_values, chart_legend_overlay)}
_READ = [(name, c) for name, m in SUITES.items() for c in m.CASES if c not in _REFUSED]


def _ours(name: str, case: str) -> xlio.Chart:
    with xlio.open(io.BytesIO(SUITES[name].base(case))) as book:
        chart = book.chart(suite.PART)
        (shown,) = book["One"].charts
        assert (shown.groups, shown.axes, shown.title) == (chart.groups, chart.axes, chart.title)
        return chart


def _values(xml: str, name: str) -> list[str]:
    return re.findall(rf'<c:{name} val="([^"]*)"/>', xml)


def _flags(xml: str, name: str) -> list[bool]:
    return [v == "1" for v in _values(xml, name)]


@pytest.mark.parametrize("folder", FOLDERS)
@pytest.mark.parametrize(("name", "case"), _READ)
def test_a_setting_left_out_is_read_as_excel_saves_it(folder, name, case):
    (xml,) = [r[2] for r in _rows(CAPTURES / folder / f"{name}.tsv", case) if r[0] == "part"]
    chart = _ours(name, case)
    groups, first = chart.groups, chart.groups[0]
    assert [chart.auto_title_deleted] == _flags(xml, "autoTitleDeleted")
    assert [chart.plot_vis_only] == _flags(xml, "plotVisOnly")
    assert [chart.disp_blanks_as] == _values(xml, "dispBlanksAs")
    assert [chart.legend_pos] == _values(xml, "legendPos")
    assert [g.vary_colors for g in groups] == _flags(xml, "varyColors")
    assert [g.grouping for g in groups if g.grouping] == _values(xml, "grouping")
    assert [str(g.gap_width) for g in groups if g.gap_width is not None] == _values(xml, "gapWidth")
    # Excel writes an overlap of 0 as none
    assert [str(g.overlap) for g in groups if g.overlap] == _values(xml, "overlap")
    assert (first.overlap is not None) == (first.type == "barChart")
    assert [a.orientation for a in chart.axes] == _values(xml, "orientation")
    assert [a.delete for a in chart.axes] == _flags(xml, "delete")
    overlays = _flags(xml, "overlay")  # the title's, then the legend's
    assert overlays == [t.overlay for t in (chart.title,) if t is not None] + [chart.legend_overlay]
    smooth = {s.smooth for g in groups if g.type in ("lineChart", "scatterChart") for s in g.series}
    if smooth:  # each series', then a line group's own, which Excel writes off
        assert smooth == {_flags(xml, "smooth")[0]}
    for t in (t for s in chart.series for t in s.trendlines):
        assert ([t.disp_r_sqr], [t.disp_eq]) == (_flags(xml, "dispRSqr"), _flags(xml, "dispEq"))
        assert [b.no_end_cap for b in first.series[0].error_bars] == _flags(xml, "noEndCap")
    linked = [a.source_linked for a in chart.axes if a.source_linked is not None]
    if linked:
        assert linked == [re.findall(r'sourceLinked="(\d)"', xml)[1] == "1"]


@pytest.mark.parametrize(("name", "case"), _READ)
def test_a_setting_left_out_is_read_as_excel_for_mac_tells_it(name, case):
    rows = _rows(CAPTURES / f"{name}.tsv", case)
    told = {r[1]: r[2] for r in rows if r[0] == "told"}
    chart = _ours(name, case)
    group = chart.groups[0]
    assert told["varied"] == str(group.vary_colors)
    assert told["visible only"] == str(chart.plot_vis_only)
    assert told["blanks"] == {"gap": "not plotted", "zero": "zero"}[str(chart.disp_blanks_as)]
    assert told["legend overlay"] == str(not chart.legend_overlay)
    series = group.series[0]
    if group.type in ("lineChart", "scatterChart"):
        assert told["smooth"] == str(series.smooth)
    else:
        assert series.smooth is None
    if series.marker is not None:
        symbol = {"auto": "automatic"}.get(series.marker.symbol, series.marker.symbol)
        assert told["marker"] == f"marker style {symbol}"
        assert float(told["marker size"]) == series.marker.size
        assert (series.marker.fill, series.marker.line, series.line) == (None, None, None)
    else:
        assert told["marker"] == "marker style none"
    if group.type == "barChart":
        assert (float(told["gap"]), float(told["overlap"])) == (group.gap_width, group.overlap)
    if chart.title is not None:  # the object model's word is the other way about
        assert told["title overlay"] == str(not chart.title.overlay)


@pytest.mark.parametrize("folder", FOLDERS)
@pytest.mark.parametrize("case", _REFUSED)
def test_excel_refuses_a_scatter_style_of_none(folder, case):
    (row,) = _rows(CAPTURES / folder / f"{suite.SUITE}.tsv", case)
    assert row[0] == "refused"
