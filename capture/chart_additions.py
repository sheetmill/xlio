"""What Excel writes of a trendline, error bars or a gradient fill given to a chart's series.

    uv run python -m capture.chart_additions write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.chart_additions read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.chart_additions mac                      # <suite>.tsv

Each case is one chart of sheet ``Data``: one Excel inserts (``INSERTED``) as ``chart_template``
does, with its style part, or one of ``chart_format``'s workbook (``STORED``), without one. On the
Mac (``MAC``) its first series changes through AppleScript's object model: ``make new trendline``
and the trendline's properties, ``error bar``, ``two color gradient`` and ``one color gradient``.
On Windows (``WINDOWS``) by keys: Chart Design > Add Chart Element > Trendline or Error Bars,
their items or the Format pane their More Options opens (its fields by Tab), and Format > Shape
Fill > Gradient for the series chosen in Chart Elements. The names the two share are the same
change, but where ``tests/test_chart_additions.py`` says otherwise: in the Windows recording
``bars_fixed`` kept Excel's own amount, the typed one not taken. Recorded: the chart's part,
whole. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import datetime
import io
import zipfile
from pathlib import Path

from capture import apply_job, chart_features, chart_format, chart_template, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _quoted

SUITE = "chart_additions"
_BASE = f"{chart_template.SUITE}_series"
# the charts: Insert > Chart's (chart_template's cases), or one of chart_format's workbook,
# which hold no style part
INSERTED = {"scatter": "scatterChart", "line": "lineChart", "column": "barChart_col",
            "bar": "barChart_bar", "scatter7": "scatterChart_7"}  # fmt: skip
STORED = {"plain_scatter": "Points", "plain_line": "Lines", "plain_column": "Columns"}


def _trend(kind: str, more: str = "") -> str:
    """A trendline of ``kind`` on the first series, then ``more`` on it, ``t``."""
    return (f"make new trendline at series 1 of c with properties {{trendline type:{kind}}}\n"
            f"set t to trendline 1 of series 1 of c\n{more}")  # fmt: skip


def _bars(kind: str, include: str = "both", direction: str = "y", amount: str = "") -> str:
    words = {"both": "both", "plus": "plus values", "minus": "minus values", "none": "none"}
    return (f"error bar (series 1 of c) direction error bar direction {direction} include error "
            f"bar include {words[include]} type error bar type {kind}{amount}\n")  # fmt: skip


_EQUATION = "set display equation of t to true\n"
_SQUARED = "set display R squared of t to true\n"
_FILL = "(fill format of chart format of series 1 of c)"
_GRADIENT = f"two color gradient {_FILL} gradient style"
# case: its chart, and the Mac's statements on the chart ``c``
MAC: dict[str, tuple[str, str]] = {
    # every type on a scatter chart, Excel's choices kept
    "trend_linear": ("scatter", _trend("linear")),
    "trend_exp": ("scatter", _trend("exponential")),
    "trend_log": ("scatter", _trend("logarithmic")),
    "trend_power": ("scatter", _trend("power")),
    "trend_poly": ("scatter", _trend("polynomial")),
    "trend_poly_3": ("scatter", _trend("polynomial", "set order of t to 3\n")),
    "trend_moving": ("scatter", _trend("moving average")),
    "trend_moving_3": ("scatter7", _trend("moving average", "set period of t to 3\n")),
    # its options
    "trend_equation": ("scatter", _trend("linear", _EQUATION)),
    "trend_squared": ("scatter", _trend("linear", _SQUARED)),
    "trend_both": ("scatter", _trend("linear", _EQUATION + _SQUARED)),
    "trend_both_off": ("scatter", _trend("linear", _EQUATION + _SQUARED
                                         + (_EQUATION + _SQUARED).replace("true", "false"))),
    "trend_forecast": ("scatter", _trend("linear", "set forward of t to 2\n"
                                         "set backward of t to 0.5\n")),
    "trend_intercept": ("scatter", _trend("linear", "set intercept of t to 0\n")),
    "trend_named": ("scatter", _trend("linear", 'set name of t to "Fit"\n')),
    "trend_two": ("scatter", _trend("linear") + "make new trendline at series 1 of c with "
                  "properties {trendline type:logarithmic}\n"),
    "trend_retyped": ("scatter", _trend("linear", _EQUATION
                                        + "set trendline type of t to polynomial\n")),
    "trend_removed": ("scatter", _trend("linear", "delete t\n")),
    # on other charts: a category axis's, one of several series, charts without a style part
    "trend_line": ("line", _trend("linear", _EQUATION + _SQUARED)),
    "trend_column": ("column", _trend("linear")),
    "trend_second": ("scatter7", "make new trendline at series 2 of c with properties "
                     "{trendline type:linear}\n"),
    "trend_plain_scatter": ("plain_scatter", _trend("linear", _EQUATION + _SQUARED)),
    "trend_plain_line": ("plain_line", _trend("linear")),
    "trend_plain_column": ("plain_column", _trend("linear")),
    # error bars: each type, with Excel's amount or one given
    "bars_error": ("column", _bars("standard error")),
    "bars_deviation": ("column", _bars("standard deviation", amount=" amount 1")),
    "bars_deviation_2": ("column", _bars("standard deviation", amount=" amount 2")),
    "bars_percent": ("column", _bars("percent", amount=" amount 5")),
    "bars_fixed": ("column", _bars("fixed value", amount=" amount 1.5")),
    "bars_custom": ("column", _bars("custom", amount=" amount 2 minus values 1")),
    "bars_plus": ("column", _bars("standard error", "plus")),
    "bars_minus": ("column", _bars("standard error", "minus")),
    "bars_no_cap": ("column", _bars("standard error")
                    + "set end style of error bars of series 1 of c to no cap\n"),
    "bars_removed": ("column", _bars("standard error")
                     + "set has error bars of series 1 of c to false\n"),
    "bars_bar": ("bar", _bars("standard error")),
    "bars_line": ("line", _bars("standard error")),
    "bars_scatter_y": ("scatter", _bars("standard error")),
    "bars_scatter_x": ("scatter", _bars("standard error", direction="x")),
    "bars_scatter_both": ("scatter", _bars("standard error", direction="x")
                          + _bars("percent", amount=" amount 5")),
    "bars_plain_column": ("plain_column", _bars("standard error")),
    "bars_plain_scatter": ("plain_scatter", _bars("standard error")),
    # gradient fills: the object model's two colors, each direction, one color, a point
    **{f"gradient_{name}": ("column", f"{_GRADIENT} {style} gradient variant 1\n")
       for name, style in (("horizontal", "horizontal"), ("vertical", "vertical"),
                           ("diagonal_up", "diagonal up"), ("corner", "from corner"))},
    "gradient_variant_2": ("column", f"{_GRADIENT} horizontal gradient variant 2\n"),
    "gradient_variant_3": ("column", f"{_GRADIENT} horizontal gradient variant 3\n"),
    "gradient_colors": ("column", f"{_GRADIENT} horizontal gradient variant 1\n"
                        f"set fore color of {_FILL} to {{255, 0, 0}}\n"
                        f"set back color of {_FILL} to {{0, 0, 255}}\n"),
    "gradient_one_color": ("column", f"one color gradient {_FILL} gradient style horizontal "
                           "gradient variant 1 degree 0.5\n"),
    "gradient_plain": ("plain_column", f"{_GRADIENT} horizontal gradient variant 1\n"),
    "gradient_point": ("column", "two color gradient (fill format of chart format of series "
                       "point 2 of series 1 of c) gradient style horizontal gradient variant 1\n"),
}  # fmt: skip

_W = {"wait": 1}
_ENTER, _ESCAPE, _SPACE = {"key": "enter"}, {"key": "escape"}, {"key": "space"}
_ALL: dict[str, object] = {"chord": ["ctrl", "a"]}
_times = chart_format._times


def _menu(menu: str, item: str) -> list[object]:
    """Chart Design > Add Chart Element > Trendline (``T``) or Error Bars (``E``) > ``item``."""
    return [*chart_features._ADD, menu, _W, item, _W]


def _pane(menu: str, tabs: int, *keys: object, several: bool = False) -> list[object]:
    """The menu's More Options, then ``tabs`` Tabs into its Format pane, and ``keys``.

    The pane opens on the icon it last showed: two Tabs on, End shows its last, the options; and
    where it stayed open, where its focus last was, so that a case closes it at its end. Four
    Tabs on are the trendline's type or the bars' direction; then the trendline's name,
    forecasts, intercept, equation and R-squared, or the bars' end style, amount and its value.
    ``several``: the chart has more series than one, and a box asks for which, its first chosen;
    the focus is then the chart's, and Format > Format Selection moves it to the pane.
    """
    asked = [_ENTER, {"wait": 2}, *chart_format._TAB, "M", {"wait": 2}] if several else []
    options = [*_times("tab", 2), {"key": "end"}, _W, *_times("tab", tabs - 2)]
    return [*_menu(menu, "M"), _W, *asked, *options, *keys, _W]


def _gradient(series: int, *keys: object) -> list[object]:
    """Format > Chart Elements, the series ``series`` Downs on; then Shape Fill > Gradient."""
    chosen = [*chart_format._TAB, "E", _W, *_times("down", series), _ENTER, _W]
    return [*chosen, *chart_format._FILL, "G", {"wait": 2}, *keys]


_KIND = 4  # the Tabs to the first group of buttons in either pane
_DARK = [*_times("down", 4), *_times("right", 1), _ENTER, _W]  # Dark Variations, Linear Down
_PANE_FILL = ["M", {"wait": 2}, *_times("tab", 4), *_times("up", 3)]
# case: its chart, and the Windows keys once the chart is inserted or selected
WINDOWS: dict[str, tuple[str, list[object]]] = {
    "trend_linear": ("scatter", _menu("T", "L")),
    "trend_exp": ("scatter", _menu("T", "E")),
    "trend_menu_forecast": ("scatter", _menu("T", "F")),
    "trend_moving": ("scatter", _menu("T", "A")),
    "trend_log": ("scatter", _pane("T", _KIND, *_times("down", 1))),
    "trend_poly": ("scatter", _pane("T", _KIND, *_times("down", 2))),
    "trend_poly_3": ("scatter", _pane("T", _KIND, *_times("down", 2), {"key": "tab"}, _W, _ALL,
                                      "3", {"key": "tab"})),
    "trend_power": ("scatter", _pane("T", _KIND, *_times("down", 3))),
    "trend_named": ("scatter", _pane("T", 5, *_times("down", 1), {"key": "tab"}, _W, _ALL, "Fit",
                                     {"key": "tab"})),
    "trend_forecast": ("scatter", _pane("T", 6, _ALL, "2", {"key": "tab"}, _W, _ALL, "0.5",
                                        {"key": "tab"})),
    "trend_intercept": ("scatter", _pane("T", 8, _SPACE)),
    "trend_equation": ("scatter", _pane("T", 9, _SPACE)),
    "trend_squared": ("scatter", _pane("T", 10, _SPACE)),
    "trend_both": ("scatter", _pane("T", 9, _SPACE, _W, {"key": "tab"}, _W, _SPACE)),
    "trend_two": ("scatter", [*_menu("T", "L"), *_menu("T", "E")]),
    "trend_removed": ("scatter", [*_menu("T", "L"), *_menu("T", "N")]),
    "trend_line": ("line", _pane("T", 9, _SPACE, _W, {"key": "tab"}, _W, _SPACE)),
    "trend_column": ("column", _menu("T", "L")),
    "trend_plain_scatter": ("plain_scatter", _pane("T", 9, _SPACE, _W, {"key": "tab"}, _W, _SPACE,
                                                   several=True)),
    "trend_plain_column": ("plain_column", [*_menu("T", "L"), _ENTER, _W]),
    "bars_error": ("column", _menu("E", "S")),
    "bars_percent": ("column", _menu("E", "P")),
    "bars_deviation": ("column", _menu("E", "D")),
    "bars_fixed_1": ("column", _menu("E", "M")),
    "bars_fixed": ("column", _pane("E", 7, _ALL, "1.5", {"key": "tab"})),
    "bars_percent_10": ("column", _pane("E", 6, *_times("down", 1), {"key": "tab"}, _W, _ALL,
                                        "10", {"key": "tab"})),
    # Custom, Specify Value: the positive values, then the negative ones
    "bars_custom_cells": ("column", _pane("E", 6, *_times("down", 4), {"key": "tab"}, _W, _ENTER,
                                          {"wait": 2}, {"picture": "custom"}, _ALL,
                                          "=Data!$C$2:$C$4", {"key": "tab"}, _ALL,
                                          "=Data!$D$2:$D$4", _W, {"picture": "cells"}, _ENTER)),
    "bars_minus": ("column", _pane("E", _KIND, *_times("down", 1))),
    "bars_plus": ("column", _pane("E", _KIND, *_times("down", 2))),
    "bars_no_cap": ("column", _pane("E", 5, {"key": "up"})),
    "bars_removed": ("column", [*_menu("E", "S"), *_menu("E", "N")]),
    "bars_bar": ("bar", _menu("E", "S")),
    "bars_line": ("line", _menu("E", "S")),
    "bars_scatter_both": ("scatter", _menu("E", "S")),
    "bars_plain_column": ("plain_column", _menu("E", "S")),
    "bars_plain_scatter": ("plain_scatter", _menu("E", "S")),
    # Shape Fill's gradients: Light Variations (Linear Down, From Center), Dark Variations
    "gradient_light_down": ("column", _gradient(7, *_times("down", 1), *_times("right", 1), _ENTER,
                                                _W)),
    "gradient_light_center": ("column", _gradient(7, *_times("down", 2), *_times("right", 1),
                                                  _ENTER, _W)),
    "gradient_dark_down": ("column", _gradient(7, *_DARK)),
    # More Gradients: the Format pane's Gradient fill, three Ups from Automatic; and its angle
    "gradient_pane": ("column", _gradient(7, *_PANE_FILL)),
    "gradient_angle": ("column", _gradient(7, *_PANE_FILL, *_times("tab", 6), _ALL, "45",
                                           {"key": "tab"}, _W)),
    "gradient_plain_dark": ("plain_column", _gradient(8, *_DARK)),
}  # fmt: skip


def base(chart: str) -> bytes:
    """The workbook a case opens: ``chart_template``'s, or ``chart_format``'s."""
    return chart_format.BOOK.read_bytes() if chart in STORED else chart_template.base(_BASE)


def records(chart: str, data: bytes) -> list[list[str]]:
    """The case's chart part, whole."""
    import xlio

    with xlio.open(io.BytesIO(data)) as book, zipfile.ZipFile(io.BytesIO(data)) as z:
        shown = [c for c in book["Data"].charts
                 if chart not in STORED or (c.frame and c.frame.name == STORED[chart])]  # fmt: skip
        return [["part", c.part, _one_line(z.read(c.part).decode())] for c in shown]


def mac() -> Path:
    """The Mac capture: ``tests/captures/chart_additions.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, (chart, statements)) in enumerate(MAC.items()):
        src = CONTAINER / f"xlio_{SUITE}_in{k}.xlsx"
        out = CONTAINER / f"xlio_{SUITE}_out{k}.xlsx"
        src.write_bytes(base(chart))
        out.unlink(missing_ok=True)
        try:
            if chart in STORED:
                chart_template._open(src, "A1")
                which = _quoted(STORED[chart])
            else:
                cells, _, item = chart_template.CASES[INSERTED[chart]]
                chart_template._open(src, cells)
                chart_template._run(
                    'tell application "System Events" to tell process "Microsoft Excel"\n'
                    f"click menu item {_quoted(item)} of {chart_template._CHART}\nend tell\ndelay 2"
                )
                if not chart_template._charts():  # a gallery: its first item
                    chart_template._run('tell application "System Events" to key code 36\ndelay 2')
                which = "1"
            chart_template._run('tell application "Microsoft Excel"\n'
                                f"set c to chart of chart object {which} of active sheet\n"
                                f"{statements}end tell\ndelay 1")  # fmt: skip
            chart_template._run(
                'tell application "Microsoft Excel" to save workbook as active workbook '
                f"filename {_quoted(str(out))} file format workbook normal file format"
            )
            lines += ["\t".join([case, *r]) for r in records(chart, out.read_bytes())]
        except RuntimeError as e:
            lines.append("\t".join([case, "refused", "", _one_line(str(e))[:1500]]))
        finally:
            chart_template._close(src, out)
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    method = (
        "a chart inserted by the menu bar's Insert > Chart through System Events into "
        "capture/chart_template.py's seven-series workbook, or one of capture/chart_format.py's "
        "workbook, its first series given a trendline, error bars or a gradient fill through "
        "AppleScript's object model, and an .xlsx copy saved"
    )
    head = [f"# suite: {SUITE} (capture/chart_additions.py mac); Excel {excel_version()} for Mac",
            edition_line(), f"# captured: {datetime.date.today()}; method: {method}",
            "case\tkind\tindex\txml"]  # fmt: skip
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


def _steps() -> dict[str, list[dict[str, object]]]:
    """Each case's chart inserted by keys, or selected (the sheet's objects, by Tab), then its
    keys, and Excel pictured."""
    out: dict[str, list[dict[str, object]]] = {}
    for case, (chart, keys) in WINDOWS.items():
        if chart in STORED:
            cells = "A20"
            first = [{"chord": ["ctrl", "alt", "5"]}, _W,
                     *_times("tab", chart_format._PLACES.index(STORED[chart]))]  # fmt: skip
        else:
            cells, insert, _ = chart_template.CASES[INSERTED[chart]]
            first = [{"key": "alt"}, "N", *insert, _W]
        # a Format pane closed by its own menu: Ctrl+Space, Close
        pane = {"key": "end"} in keys or keys[-len(_PANE_FILL) :] == _PANE_FILL or "45" in keys
        close = [{"chord": ["ctrl", "space"]}, _W, "c", _W] if pane else []
        after = [{"picture": case.replace("_", "")}, *close, _ESCAPE]
        out[case] = [{"op": "press_keys", "sheet": "Data", "select": cells,
                      "keys": [*first, *keys, *after]}]  # fmt: skip
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: give a chart's series a trendline, error bars or a gradient fill by the "
        "ribbon's keys, and save an .xlsx copy"
    )
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    paths = {}
    for case, (chart, _) in WINDOWS.items():
        paths[case] = folder / f"{case}.xlsx"
        paths[case].write_bytes(base(chart))
    return apply_job.write(job_id, out, purpose, _steps(), paths)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/chart_additions.tsv`` and its job."""
    method = [
        "method: the job beside this file inserts a chart by keys into a copy of",
        "  capture/chart_template.py's seven-series workbook, or selects one of",
        "  capture/chart_format.py's workbook, gives its series a trendline, error bars or a",
        "  gradient fill by the ribbon's key tips and the Format pane, and saves an .xlsx copy",
    ]
    return apply_job.read(
        SUITE, "capture/chart_additions.py", method, job, result, _steps(), lambda _: [],
        case_records=lambda case, data: records(WINDOWS[case][0], data), refusals=True,
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
