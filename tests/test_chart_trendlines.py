"""xlio's trendlines, error bars and gradient fills against Excel's (capture ``chart_additions``,
both platforms)."""

from __future__ import annotations

import io
import re

import pytest
from capture import chart_additions as suite

import xlio
import xlio.edit
from tests.test_chart_add import BOOK, BOX
from tests.test_chart_setters import _changed, _same
from tests.test_pivot_refresh import CAPTURES, _rows
from xlio.edit import ChartGradient

_ADDED = re.compile(r"<c:trendline>.*?</c:trendline>|<c:errBars>.*?</c:errBars>")
_REF = {"plus": ("Data!$C$2:$C$4", (1, 2, 3)), "minus": ("Data!$D$2:$D$4", (5, 7, 4))}


def _cells(way: str) -> tuple[str, xlio.NumCache]:
    reference, values = _REF[way]
    points = tuple(xlio.CachePoint(k, str(v)) for k, v in enumerate(values))
    return reference, xlio.NumCache("General", len(values), points)


def _trend(*args, **options):  # type: ignore[no-untyped-def]
    return lambda c, ser: c.add_trendline(ser, *args, **options)


def _bars(*args, **options):  # type: ignore[no-untyped-def]
    return lambda c, ser: c.set_error_bars(ser, *args, **options)


def _both(*changes):  # type: ignore[no-untyped-def]
    return lambda c, ser: [change(c, ser) for change in changes]


def _retyped(c, ser):  # type: ignore[no-untyped-def]
    c.set_trendline(c.add_trendline(ser, disp_eq=True), type="poly")


def _off(c, ser):  # type: ignore[no-untyped-def]
    where = c.add_trendline(ser, disp_eq=True, disp_r_sqr=True)
    c.set_trendline(where, disp_eq=False, disp_r_sqr=False)


# case of the capture: what makes it; in the first series
MAC = {
    "trend_linear": _trend(),
    "trend_exp": _trend("exp"),
    "trend_log": _trend("log"),
    "trend_power": _trend("power"),
    "trend_poly": _trend("poly"),
    "trend_poly_3": _trend("poly", order=3),
    "trend_moving": _trend("movingAvg"),
    "trend_moving_3": _trend("movingAvg", period=3),
    "trend_equation": _trend(disp_eq=True),
    "trend_squared": _trend(disp_r_sqr=True),
    "trend_both": _trend(disp_eq=True, disp_r_sqr=True),
    "trend_both_off": _off,
    "trend_forecast": _trend(forward=2, backward=0.5),
    "trend_intercept": _trend(intercept=0),
    "trend_named": _trend(name="Fit"),
    "trend_two": _both(_trend(), _trend("log")),
    "trend_retyped": _retyped,
    "trend_removed": lambda c, ser: c.remove_trendline(c.add_trendline(ser)),
    "trend_line": _trend(disp_eq=True, disp_r_sqr=True),
    "trend_column": _trend(),
    "trend_second": lambda c, ser: c.add_trendline(f"{ser}[1]"),
    "trend_plain_scatter": _trend(disp_eq=True, disp_r_sqr=True),
    "trend_plain_line": _trend(),
    "trend_plain_column": _trend(),
    "bars_error": _bars("stdErr"),
    "bars_deviation": _bars("stdDev"),
    "bars_deviation_2": _bars("stdDev", val=2),
    "bars_percent": _bars("percentage"),
    "bars_fixed": _bars("fixedVal", val=1.5),
    "bars_custom": _bars("cust", plus=2, minus=1),
    "bars_plus": _bars("stdErr", err_bar_type="plus"),
    "bars_minus": _bars("stdErr", err_bar_type="minus"),
    "bars_no_cap": _bars("stdErr", no_end_cap=True),
    "bars_removed": _both(_bars("stdErr"), _bars(None)),
    "bars_bar": _bars("stdErr", err_dir="y"),
    "bars_line": _bars("stdErr"),
    "bars_scatter_y": _bars("stdErr", err_dir="y"),
    "bars_scatter_x": _bars("stdErr", err_dir="x"),
    "bars_scatter_both": _both(_bars("percentage", err_dir="y"), _bars("stdErr", err_dir="x")),
    "bars_plain_column": _bars("stdErr"),
    "bars_plain_scatter": _bars("stdErr", err_dir="y"),
}
_PAIR = _both(_bars("stdErr", err_dir="x"), _bars("stdErr", err_dir="y"))
WINDOWS = {
    # the amount typed for bars_fixed was not taken in the Windows recording
    **{c: MAC[c] for c in suite.WINDOWS if c in MAC and c != "bars_fixed"},
    "trend_menu_forecast": _trend(forward=2),
    "trend_two": _both(_trend(), _trend("exp")),
    "bars_fixed_1": _bars("fixedVal", val=5),
    "bars_percent_10": _bars("percentage", val=10),
    "bars_custom_cells": _bars("cust", plus=_cells("plus"), minus=_cells("minus")),
    "bars_minus": _bars("fixedVal", val=5, err_bar_type="minus"),
    "bars_plus": _bars("fixedVal", val=5, err_bar_type="plus"),
    "bars_no_cap": _bars("fixedVal", val=5, no_end_cap=True),
    "bars_scatter_both": _PAIR,
    "bars_plain_column": _both(_bars("stdErr"), lambda c, s: c.set_error_bars(f"{s}[1]", "stdErr")),
    "bars_plain_scatter": _both(
        _PAIR, *(lambda c, s, w=w: c.set_error_bars(f"{s}[1]", "stdErr", err_dir=w) for w in "xy")
    ),
}
_CASES = [(f, c) for f, cases in (("", MAC), ("windows", WINDOWS)) for c in cases]


def _excel(folder: str, case: str) -> str:
    ((_, _, xml),) = _rows(CAPTURES / folder / f"{suite.SUITE}.tsv", case)
    return xml


def _bytes(xml: str) -> bytes:
    return xml.replace("\\r\\n", "\r\n").encode()


def _first(xml: str) -> str:
    group = next(g for g in ("barChart", "lineChart", "scatterChart") if f"<c:{g}>" in xml)
    return f"chart/plotArea/{group}/ser"


def _stored(chart: bytes, change) -> str:  # type: ignore[no-untyped-def]
    """As ``_changed``, the chart in the file already, without a style part."""
    stored, out = io.BytesIO(), io.BytesIO()
    with xlio.edit.open(BOOK) as package:
        part = package.sheet("One").add_chart(chart, box=BOX).part
        package.save_to(stored)
    with xlio.edit.open(stored) as package:
        change(package.chart(part))
        package.save_to(out)
    with xlio.edit.open(out) as package:
        return package.read(part).decode().replace("\r\n", "\\r\\n")


@pytest.mark.parametrize(("folder", "case"), _CASES)
def test_excel_s_chart_is_made_again_from_the_one_without_them(folder, case):
    xml = _excel(folder, case)
    change = (WINDOWS if folder else MAC)[case]
    run = _stored if "_plain_" in case else _changed
    ours = run(_bytes(_ADDED.sub("", xml)), lambda c: change(c, _first(xml)))
    assert _same(ours, xml)
    assert ("_removed" in case) == (_ADDED.search(xml) is None)


@pytest.mark.parametrize("case", [c for c in suite.MAC if c.startswith("gradient_")])
def test_a_gradient_is_written_as_excel_writes_two_colors(case):
    xml = _excel("", case)
    first, last = re.findall(r'<a:gs pos="(?:0|100000)"><a:srgbClr val="(\w+)"/>', xml)
    angle = re.search(r'<a:lin ang="(\d+)"', xml)
    if angle is None or case.endswith("_point"):
        pytest.skip("a rectangular gradient, or a point's: not written")
    stops = [(0, first), (1, last)]
    if case.endswith("variant_3"):
        stops.insert(1, (0.5, "FFFFFF"))
    gradient = ChartGradient(stops, int(angle[1]) / 60_000)
    plain = re.sub(r"<a:gradFill.*?</a:gradFill>",
                   '<a:solidFill><a:schemeClr val="accent1"/></a:solidFill>', xml)  # fmt: skip
    ours = _changed(_bytes(plain), lambda c: c.set_series(_first(xml), color=gradient))
    assert _same(ours, xml)


@pytest.mark.parametrize(("folder", "case"), _CASES)
def test_they_are_read_as_stored(folder, case):
    xml = _excel(folder, case)
    chart = _read(_bytes(xml))
    lines = [t for s in chart.series for t in s.trendlines]
    bars = [b for s in chart.series for b in s.error_bars]
    assert len(lines) == xml.count("<c:trendline>")
    assert len(bars) == xml.count("<c:errBars>")
    for t in lines:
        assert (t.disp_eq, t.disp_r_sqr) == (
            'dispEq val="1"' in xml, 'dispRSqr val="1"' in xml)  # fmt: skip
        assert t.where.startswith(_first(xml))


def _read(chart: bytes) -> xlio.Chart:
    out = io.BytesIO()
    with xlio.edit.open(BOOK) as package:
        part = package.sheet("One").add_chart(chart, box=BOX).part
        package.save_to(out)
    with xlio.open(out) as book:
        return book.chart(part)


def test_what_is_read_by_name():
    (line,) = _read(_bytes(_excel("", "trend_named"))).series[0].trendlines
    assert (line.type, line.name, line.order, line.intercept) == ("linear", "Fit", None, None)
    (line,) = _read(_bytes(_excel("", "trend_forecast"))).series[0].trendlines
    assert (line.forward, line.backward, line.name) == (2.0, 0.5, None)
    (bars,) = _read(_bytes(_excel("windows", "bars_custom_cells"))).series[0].error_bars
    assert (bars.err_dir, bars.err_bar_type, bars.err_val_type) == (None, "both", "cust")
    assert (bars.plus.reference, bars.minus.reference) == ("Data!$C$2:$C$4", "Data!$D$2:$D$4")
    assert [p.value for p in bars.plus.cache.points] == [1.0, 2.0, 3.0]
    x, y = _read(_bytes(_excel("windows", "bars_scatter_both"))).series[0].error_bars
    assert (x.err_dir, y.err_dir, x.val, x.no_end_cap) == ("x", "y", None, False)
    fill = _read(_bytes(_excel("", "gradient_colors"))).series[0].fill
    assert (fill.kind, fill.angle, [s.position for s in fill.stops]) == ("gradFill", 90.0, [0, 1])
    assert _read(_bytes(_excel("", "bars_line"))).series[0].fill is None


def _refused(case: str, change, match: str, error=ValueError) -> None:  # type: ignore[no-untyped-def]
    xml = _excel("", case)
    with pytest.raises(error, match=match):
        _changed(_bytes(xml), lambda c: change(c, _first(xml)))


@pytest.mark.parametrize(
    ("case", "change", "match"),
    [
        ("trend_removed", _trend("cubic"), "type is one of"),
        ("trend_removed", _trend("linear", order=2), "takes no order"),
        ("trend_removed", _trend("log", intercept=1), "takes no intercept"),
        ("trend_removed", _trend("movingAvg", disp_eq=True), "takes no disp_eq"),
        ("trend_removed", _trend("poly", order=7), "order is from 2 to 6"),
        ("trend_removed", _trend("movingAvg", period=1), "period is from 2"),
        ("trend_removed", _trend(forward=-1), "forward"),
        ("trend_removed", _trend(intercept=float("nan")), "intercept"),
        ("trend_removed", _trend(name="a\0"), "a character XML cannot hold"),
        ("bars_removed", _bars("stdErr", err_dir="x"), "along x"),
        ("bars_removed", _bars("fixedVal"), "without val"),
        ("bars_removed", _bars("stdErr", val=1), "take none"),
        ("bars_removed", _bars("cust", plus=1), "without their minus"),
        ("bars_removed", _bars("stdDev", plus=1), "are for error bars of cust"),
        ("bars_removed", _bars("percentage", val=-1), "not negative"),
        ("bars_removed", _bars("median"), "one of fixedVal"),
        ("bars_removed", _bars("stdErr", err_bar_type="up"), "both, plus or minus"),
        ("trend_removed", _bars("stdErr"), "give err_dir"),
        ("trend_removed", lambda c, s: c.set_series(s, color=ChartGradient([(0, "FF0000"),
                                                                            (1, "00FF00")])),
         "which has a line"),
    ],
)  # fmt: skip
def test_what_excel_does_not_offer_is_refused(case, change, match):
    _refused(case, change, match)


def test_places_without_them_are_refused():
    _refused("trend_linear", lambda c, s: c.add_trendline(f"{s}[4]"), "no series", KeyError)
    _refused("trend_linear", lambda c, s: c.set_trendline(f"{s}/trendline[1]"), "no trendline",
             KeyError)  # fmt: skip
    _refused("trend_linear", lambda c, s: c.remove_trendline(s), "no trendline", KeyError)
    _refused("bars_error", lambda c, s: c.set_error_bars(f"{s}[2]", None), "no series", KeyError)


def test_a_stacked_group_and_a_pie_get_none():
    def stacked(c, ser):  # type: ignore[no-untyped-def]
        c.set_group(ser.rpartition("/")[0], grouping="stacked", overlap=100)
        c.add_trendline(ser)

    _refused("bars_removed", stacked, "stacked group")
    for change in (_trend(), _bars("stdErr")):
        with pytest.raises(ValueError, match="series of a pieChart: not recorded"):
            _changed(xlio.chart_template("pieChart"),
                     lambda c, change=change: change(c, "chart/plotArea/pieChart/ser"))  # fmt: skip


def test_error_bars_given_again_replace_one_direction_and_keep_its_look():
    xml = _excel("windows", "bars_scatter_both")
    styled = xml.replace('<a:ln w="9525" cap="flat"', '<a:ln w="12700" cap="flat"', 1)  # x's
    ser = _first(xml)
    ours = _changed(_bytes(styled), lambda c: c.set_error_bars(
        ser, "percentage", err_dir="x", val=20))  # fmt: skip
    x, y = re.findall(r"<c:errBars>.*?</c:errBars>", ours)
    assert 'w="12700"' in x
    assert '<c:val val="20"/>' in x
    assert y == re.findall(r"<c:errBars>.*?</c:errBars>", xml)[1]
    gone = _changed(_bytes(xml), lambda c: c.set_error_bars(ser, None, err_dir="y"))
    assert re.findall(r'<c:errDir val="(\w)"', gone) == ["x"]


def test_a_trendline_s_options_are_set_and_taken_back():
    xml = _excel("", "trend_named")
    line = f"{_first(xml)}/trendline"

    def change(c):  # type: ignore[no-untyped-def]
        c.set_trendline(line, forward=3, intercept=1.5)
        c.set_trendline(line, name="auto", forward=0, intercept="auto")

    assert _same(_changed(_bytes(xml), change), _excel("", "trend_linear"))
    retyped = _changed(_bytes(_excel("", "trend_poly_3")), lambda c: c.set_trendline(
        line, type="movingAvg"))  # fmt: skip
    assert _same(retyped, _excel("", "trend_moving"))


@pytest.mark.parametrize(
    ("stops", "angle", "match"),
    [
        ([(0, "FF0000")], 0, "from 2 to 10"),
        ([(0.5, "FF0000"), (0.2, "00FF00")], 0, "in order"),
        ([(0, "FF0000"), (1.2, "00FF00")], 0, "from 0 to 1"),
        ([(0, "FF0000"), (1, "00FF00")], 360, "less than 360"),
        ([(0, "red"), (1, "00FF00")], 0, "not a color"),
    ],
)
def test_a_gradient_out_of_bounds_is_refused(stops, angle, match):
    with pytest.raises(ValueError, match=match):
        ChartGradient(stops, angle)
