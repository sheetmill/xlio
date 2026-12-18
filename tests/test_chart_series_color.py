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
