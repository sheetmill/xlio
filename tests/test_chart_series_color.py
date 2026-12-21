"""A line or scatter series' color: its line, and its markers' fill and border, as Excel's
automatic color covers them (capture ``chart_series_color``, both platforms)."""

from __future__ import annotations

import io
import re
import xml.etree.ElementTree as ET

import pytest
from capture import chart_series_color as suite

import xlio
import xlio.edit
from tests.test_pivot_refresh import CAPTURES, _rows
from xlio._charts import with_series_look

pytest.importorskip("xlsxwriter")
_C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
_A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
# each element the automatic color covers
_PARTS = {
    "line": f"{_C}spPr/{_A}ln",
    "fill": f"{_C}marker/{_C}spPr",
    "border": f"{_C}marker/{_C}spPr/{_A}ln",
}


def _ser(chart: str) -> str:
    kind = "lineChart" if chart.startswith("line") else "scatterChart"
    return f"chart/plotArea/{kind}/ser"


def _set(chart: str, form: str, color: object, **more: object) -> str:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(suite.base(chart, form))) as package:
        package.chart(suite.PART).set_series(_ser(chart), color=color, **more)  # type: ignore[arg-type]
        package.save_to(out)
    with xlio.open(out) as book:
        return book.parts.read(suite.PART).decode()


def _excel(folder: str, case: str) -> str:
    (row,) = _rows(CAPTURES / folder / f"{suite.SUITE}.tsv", case)
    assert row[0] == "part", row
    return row[2]


def _colors(xml: str) -> dict[str, str]:
    """Each element's fill: its color, ``noFill``, or none of its own."""
    ser = ET.fromstring(xml.replace("\\r\\n", "\n").split("?>", 1)[1]).find(f".//{_C}ser")
    assert ser is not None
    out = {}
    for name, path in _PARTS.items():
        held = ser.find(path)
        fills = [] if held is None else [e for e in held if e.tag.endswith("Fill")]
        color = [c for f in fills for c in f]
        out[name] = (color[0].get("val", "") if color else
                     fills[0].tag.removeprefix(_A) if fills else "")  # fmt: skip
    return out


_MARKERS = [c for c in suite.CHARTS if "markers" in c or c == "scatter"]


@pytest.mark.parametrize("form", ["plain", "bare"])
@pytest.mark.parametrize("chart", list(suite.CHARTS))
def test_a_color_covers_what_excel_s_commands_color_together(chart, form):
    ours = _colors(_set(chart, form, "00B050"))
    line, fill = (_colors(_excel("", f"{chart}_{form}_{command}")) for command in ("line", "fill"))
    assert ours["line"] == line["line"]
    assert ours["fill"] == fill["fill"] == ("00B050" if chart in _MARKERS else "")
    # the object model leaves a bare scatter's border empty by its line format
    fore = _colors(_excel("", f"{chart}_{form}_fore"))
    assert ours["border"] == fore["border"] == ("00B050" if chart in _MARKERS else "")


@pytest.mark.parametrize("form", ["plain", "bare"])
@pytest.mark.parametrize("chart", list(suite.CHARTS))
def test_the_color_of_a_series_changes_nothing_else(chart, form):
    stored, ours = suite.part(chart, form), _set(chart, form, "00B050")
    strip = re.compile(r"<a:solidFill>.*?</a:solidFill>|</?c:spPr>|</?a:ln>")
    assert strip.sub("", ours) == strip.sub("", stored)


_THEME = '<a:solidFill><a:schemeClr val="bg1"><a:lumMod val="85000"/></a:schemeClr></a:solidFill>'
_RANDOM = re.compile(r'uniqueId val="[^"]*"|(?:axId|crossAx) val="\d+"')


def _ser_xml(xml: str) -> str:
    (ser,) = re.findall(r"<c:ser>.*</c:ser>", xml, re.S)
    return _RANDOM.sub("", ser)


def _given(xml: str) -> str:
    """Excel's series with the menu's color as the tests give it."""
    return _ser_xml(xml).replace(_THEME, '<a:solidFill><a:srgbClr val="00B050"/></a:solidFill>')


def test_shape_outline_and_shape_fill_together_write_the_series_color():
    ours = _ser_xml(_set("line_markers", "bare", "00B050"))
    assert ours == _given(_excel("windows", "line_markers_bare_both"))


@pytest.mark.parametrize("form", ["styled", "plain", "bare"])
def test_shape_outline_alone_would_join_a_scatter_chart_s_markers(form):
    drawn = _colors(_excel("windows", f"scatter_{form}_outline"))
    assert (drawn["line"], drawn["border"]) == ("bg1", "bg1")
    border = _colors(_excel("windows", "scatter_styled_pane_border"))
    assert (border["line"], border["border"]) == ("noFill", "bg1")
    if form != "styled":
        assert _colors(_set("scatter", form, "00B050"))["line"] == "noFill"


def test_automatic_takes_out_what_the_pane_s_three_automatics_do():
    pane = {name: _colors(_excel("windows", f"line_markers_red_pane_{name}_auto"))
            for name in _PARTS}  # fmt: skip
    for name, colors in pane.items():
        assert colors == {n: "" if n == name else "FF0000" for n in _PARTS}
    ours = _set("line_markers", "red", "auto")
    assert _colors(ours) == dict.fromkeys(_PARTS, "")
    # the line and the border whole, the fill alone
    assert "<a:ln" not in _ser_xml(ours)
    assert "<a:ln" not in _excel("windows", "line_red_pane_line_auto").split("<c:ser>")[1].split(
        "</c:ser>")[0]  # fmt: skip
    assert _ser_xml(_set("line", "red", "auto")) == _ser_xml(
        _excel("windows", "line_red_pane_line_auto")
    )


def test_automatic_in_a_chart_with_a_style_part_is_the_style_s_color_written_out():
    excel = _colors(_excel("windows", "line_markers_styled_colored_auto"))
    assert excel == dict.fromkeys(_PARTS, "accent1")
    red, stored = (suite.part("line_markers", form).encode() for form in ("red", "plain"))
    assert with_series_look(red, suite.PART, _ser("line_markers"), {"color": "auto"}) == stored


@pytest.mark.parametrize("folder", ["windows", ""])
def test_the_automatic_color_is_written_out_only_with_a_style_part(folder):
    for chart, shown in (("line", ("accent1", "", "")), ("line_markers", ("accent1",) * 3),
                         ("scatter", ("noFill", "accent1", "accent1"))):  # fmt: skip
        styled = _colors(_excel(folder, f"{chart}_styled_saved"))
        assert tuple(styled.values()) == shown
        bare = _colors(_excel(folder, f"{chart}_bare_saved"))
        assert set(bare.values()) <= {"", "noFill"}


def test_a_marker_given_with_a_color_takes_it():
    xml = _set("line", "plain", "00B050", marker="circle")
    assert _colors(xml) == {"line": "00B050", "fill": "00B050", "border": "00B050"}


def test_colors_not_recorded_are_refused():
    gradient = xlio.edit.ChartGradient(((0.0, "FF0000"), (1.0, "0000FF")))
    with pytest.raises(ValueError, match="a gradient for a line"):
        _set("line", "plain", gradient)
    with pytest.raises(ValueError, match="neither a line nor markers"):
        _set("scatter", "plain", "00B050", marker="none")
    radar = suite.part("line", "plain").replace("lineChart", "radarChart").encode()
    with pytest.raises(ValueError, match="a series of a radarChart: not recorded"):
        with_series_look(radar, suite.PART, "chart/plotArea/radarChart/ser", {"color": b"<a/>"})


@pytest.mark.parametrize("form", ["plain", "bare", "red"])
@pytest.mark.parametrize("chart", list(suite.CHARTS))
def test_each_element_s_color_is_read(chart, form):
    with xlio.open(io.BytesIO(suite.base(chart, form))) as book:
        read = book.chart(suite.PART)
    (series,) = read.series
    assert series.marker is not None
    assert series.marker.where == f"{_ser(chart)}/marker"
    assert (series.marker.symbol, series.marker.size) == (
        ("circle", 5) if chart in _MARKERS else ("none", 5))  # fmt: skip
    found = {"line": series.line, "fill": series.marker.fill, "border": series.marker.line}
    kinds = {"line": lambda e: e.fill, "border": lambda e: e.fill, "fill": lambda e: e.kind}
    values = {n: "" if e is None else (e.color.value if e.color else kinds[n](e) or "")
              for n, e in found.items()}  # fmt: skip
    assert values == _colors(suite.part(chart, form))
    held = {u.path.partition("/ser/")[2] for u in read.unparsed}
    assert "smooth" not in held
    assert "marker" not in held  # its look modeled, with or without spPr
