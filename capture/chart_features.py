"""What Excel writes when a person changes a feature of a chart it inserted: xlio's chart setters.

    uv run python -m capture.chart_features write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.chart_features read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.chart_features mac                      # <suite>.tsv

Each case (``CASES``) opens the base of ``chart_template``'s seven-series suite, inserts a clustered
column chart over a range (``A1:B4``, one series and no legend; ``A6:H14``, seven series and a
legend on the right) as ``chart_template`` does, or a stacked or 100% stacked one (the column
gallery's next items, and the bar gallery's: on the Mac a bar chart's type changed), makes one
change, and saves an ``.xlsx`` copy: a legend at each position (Top Right in the Format Legend pane,
by Tab and Down) or none, the chart title none, a typed text or a typed cell reference, or added
back (with a typed text); an axis removed; gridlines removed or added; data labels at each position,
a callout (Windows only) or none; an axis title; the horizontal axis a text or a date axis, or in
reverse order (the text axis in its Format Axis pane, by Tab); the vertical axis's bounds, units and
number format; colors varied by point (Windows: Format > Chart Elements, the series, and its Format
Data Series pane); the Combo gallery's column and line chart, the line on a secondary axis or not
(``A6:C14``, two series; the Mac's series made a line, on the secondary axis); and a line chart with
markers and the scatter charts with smooth or straight lines; and on Insert > Chart's bar, line,
scatter and pie charts, each of Add Chart Element's three gridline toggles (not on the pie) and data
labels at two positions (Windows only, the menu pictured) (their galleries' items; the Mac's insert
its Line or X Y (Scatter) item, then the chart type). On Windows by the Chart Design tab's key tips
(``press_keys``: Alt, JC, then Add Chart Element, A, and its menus); and Change Chart Type's Combo
page on an existing chart (Chart Design, C); on the Mac, whose menu bar has no Add Chart Element,
the ribbon's Add Chart Element through System Events for data labels, and otherwise AppleScript's
object model of the chart (``has legend``, ``position of legend object``, ``has title``, ``chart
title text``, ``formula`` of the title, ``chart type``, ``set has axis``, an axis's gridlines,
title, category type, reverse order, bounds and units, ``apply data labels`` and each label's
position, a series' chart type and axis group; its ``set chart element``, Add Chart Element's
command, is not understood there). And ``chart_sheet``: the column chart moved to a new chart sheet,
``Chart1`` (Chart Design > Move Chart on Windows, ``chart location`` on the Mac). On Windows the
axis fields but the text axis are set by the job format's ``chart_axis``, Excel's object model
(``_FIELDS``), in the version that lists it:
https://github.com/sheetmill/sheetmill/blob/54814f77946210b81d79a36259a3caa10d8d5632/docs/capture-jobs.md

Recorded per case as for ``chart_template``, and where the workbook has a chart
sheet, its workbook part, relationships and chart sheet parts whole (the folder it was saved in left
out). Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, chart_template, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _quoted

SUITE = "chart_features"
_INSERT = chart_template.CASES["barChart_col"][1]
_LEGEND = {"r": "R", "b": "B", "t": "T", "l": "L", "none": "N"}
_MAC_LEGEND = {"r": "right", "b": "bottom", "t": "top", "l": "left"}
_ADD = [{"key": "alt"}, "JC", {"wait": 1}, "A", {"wait": 1}]  # Chart Design > Add Chart Element
_PANE = [*_ADD, "L", {"wait": 1}, "M", {"wait": 2}]  # Legend > More Legend Options: the pane
_GALLERY = ["C1", {"wait": 1}]
# case: the range the chart is inserted over, the Windows insert keys (after Alt, N) and keys
# after it, and the Mac's statements on its chart ``c``
CASES: dict[str, tuple[str, list[object], list[object], str]] = {
    **{f"legend_{pos}": ("A1:B4", _INSERT, [*_ADD, "L", {"wait": 1}, letter, {"wait": 1}],
                         "set has legend of c to true\nset position of legend object of c to "
                         f"legend position {_MAC_LEGEND[pos]}\n")
       for pos, letter in _LEGEND.items() if pos != "none"},
    "legend_none": ("A6:H14", _INSERT, [*_ADD, "L", {"wait": 1}, "N", {"wait": 1}],
                    "set has legend of c to false\n"),
    # Top Right: in the Format Legend pane, its position's buttons four Tabs on, then Down
    "legend_tr": ("A1:B4", _INSERT, [*_PANE, *[{"key": "tab"}] * 4, {"key": "down"}, {"wait": 1},
                                     {"key": "escape"}],
                  "set has legend of c to true\nset position of legend object of c to "
                  "legend position corner\n"),
    "title_none": ("A1:B4", _INSERT, [*_ADD, "C", {"wait": 1}, "N", {"wait": 1}],
                   "set has title of c to false\n"),
    "title_text": ("A6:H14", _INSERT, [*_ADD, "C", {"wait": 1}, "A", {"wait": 1}, "Sales",
                                       {"key": "enter"}, {"wait": 1}],
                   "set has title of c to true\n"
                   'set chart title text of chart title of c to "Sales"\n'),
    "title_reference": ("A6:H14", _INSERT, [*_ADD, "C", {"wait": 1}, "A", {"wait": 1},
                                            "=Data!$A$1", {"key": "enter"}, {"wait": 1}],
                        "set has title of c to true\n"
                        'set formula of chart title of c to "=Data!$A$1"\n'),
    # the column gallery's next items: Stacked Column, 100% Stacked Column
    "grouping_stacked": ("A6:H14", [*_GALLERY, {"key": "right"}, {"key": "enter"}], [],
                         "set chart type of c to column stacked\n"),
    "grouping_percent": ("A6:H14", [*_GALLERY, {"key": "right"}, {"key": "right"},
                                    {"key": "enter"}], [],
                         "set chart type of c to column stacked 100\n"),
}  # fmt: skip
_W = {"wait": 1}
_AXIS = {"cat": "category axis", "val": "value axis"}


def _axis(kind: str) -> str:
    """The Mac's primary axis of ``kind``, on chart ``c``."""
    return f"(get axis c axis type {_AXIS[kind]} which axis primary axis)"


def _labels(*items: str) -> str:
    """No Mac route for data labels: its menu bar has no Add Chart Element, and System Events
    found none in its ribbon (two runs, recorded): the cases run on Windows alone."""
    del items
    return ""


# Add Chart Element's other menus (Axes X, Axis Titles A, Data Labels D, Gridlines G); the
# horizontal axis's Format Axis pane (Axes > More Axis Options: its axis type four Tabs on, its
# reverse order seven); the line and scatter galleries' other items
_PANE_AXIS = [*_ADD, "X", _W, "M", {"wait": 2}]


def _tabs(n: int) -> list[object]:
    """``n`` Tabs, a second apart: the pane loses keys sent faster."""
    return [x for _ in range(n) for x in ({"key": "tab"}, _W)]


_LINE = chart_template.CASES["lineChart"][1][:2]
_SCATTER = chart_template.CASES["scatterChart"][1][:2]
CASES.update({
    "axis_cat_deleted": ("A1:B4", _INSERT, [*_ADD, "X", _W, "H", _W],
                         "set has axis c axis exists false axis type category axis axis group "
                         "primary axis\n"),
    "axis_val_deleted": ("A1:B4", _INSERT, [*_ADD, "X", _W, "V", _W],
                         "set has axis c axis exists false axis type value axis axis group "
                         "primary axis\n"),
    "grid_major_none": ("A1:B4", _INSERT, [*_ADD, "G", _W, "H", _W],
                        f"set has major gridlines of {_axis('val')} to false\n"),
    "grid_major_vertical": ("A1:B4", _INSERT, [*_ADD, "G", _W, "V", _W],
                            f"set has major gridlines of {_axis('cat')} to true\n"),
    "grid_minor_horizontal": ("A1:B4", _INSERT, [*_ADD, "G", _W, "Z", _W],
                              f"set has minor gridlines of {_axis('val')} to true\n"),
    "labels_center": ("A1:B4", _INSERT, [*_ADD, "D", _W, "C", _W], _labels("Center")),
    "labels_inside_end": ("A1:B4", _INSERT, [*_ADD, "D", _W, "E", _W], _labels("Inside End")),
    "labels_inside_base": ("A1:B4", _INSERT, [*_ADD, "D", _W, "B", _W], _labels("Inside Base")),
    "labels_outside_end": ("A1:B4", _INSERT, [*_ADD, "D", _W, "O", _W], _labels("Outside End")),
    "labels_callout": ("A1:B4", _INSERT, [*_ADD, "D", _W, "U", _W], _labels("Data Callout")),
    "labels_none": ("A1:B4", _INSERT, [*_ADD, "D", _W, "O", _W, *_ADD, "D", _W, "N", _W],
                    _labels("Outside End", "None")),
    "axis_title_cat": ("A1:B4", _INSERT, [*_ADD, "A", _W, "H", _W, "Region", {"key": "enter"}, _W],
                       f"set has title of {_axis('cat')} to true\n"
                       f"set caption of axis title of {_axis('cat')} to \"Region\"\n"),
    "axis_title_val": ("A1:B4", _INSERT, [*_ADD, "A", _W, "V", _W, "Units", {"key": "enter"}, _W],
                       f"set has title of {_axis('val')} to true\n"
                       f"set caption of axis title of {_axis('val')} to \"Units\"\n"),
    "title_added": ("A1:B4", _INSERT, [*_ADD, "C", _W, "N", _W, *_ADD, "C", _W, "A", _W],
                    "set has title of c to false\nset has title of c to true\n"),
    "title_added_text": ("A1:B4", _INSERT, [*_ADD, "C", _W, "N", _W, *_ADD, "C", _W, "A", _W,
                                            "Total", {"key": "enter"}, _W],
                         "set has title of c to false\nset has title of c to true\n"
                         'set chart title text of chart title of c to "Total"\n'),
    "axis_cat_text": ("A1:B4", _INSERT, [*_PANE_AXIS, *_tabs(4), {"key": "down"}, _W,
                                         {"key": "escape"}],
                      f"set category type of {_axis('cat')} to category scale\n"),
    "axis_cat_date": ("A1:B4", _INSERT, [],
                      f"set category type of {_axis('cat')} to time scale\n"),
    "axis_cat_reversed": ("A1:B4", _INSERT, [],
                          f"set reverse plot order of {_axis('cat')} to true\n"),
    # the vertical axis's bounds and units
    **{f"axis_val_{name}": ("A1:B4", _INSERT, [],
                            f"set {mac} of {_axis('val')} to {value}\n")
       for name, value, mac in [("min", "5", "minimum scale"),
                                      ("max", "30", "maximum scale"),
                                      ("major", "4", "major unit"),
                                      ("minor", "1", "minor unit")]},
    # the Combo gallery (Insert, SD): Clustered Column - Line, then the same on a secondary axis
    "combo_line": ("A6:C14", ["SD", _W, {"key": "enter"}], [],
                   "set chart type of series 2 of c to line chart\n"),
    "combo_secondary": ("A6:C14", ["SD", _W, {"key": "right"}, {"key": "enter"}], [],
                        "set chart type of series 2 of c to line chart\n"
                        "set axis group of series 2 of c to secondary axis\n"),
    # Change Chart Type (Chart Design, C) on a clustered column chart: its list of types (Tab),
    # Combo last (End), Enter; on a secondary axis, the Combo page's second preset (Tab, Right)
    "combo_change_line": ("A6:C14", _INSERT, [{"key": "alt"}, "JC", _W, "C", {"wait": 2},
                                              {"picture": "ct0"}, {"key": "tab"}, _W,
                                              {"picture": "ct1"}, {"key": "end"}, _W,
                                              {"picture": "ct2"}, {"key": "enter"}, {"wait": 2}],
                          "set chart type of series 2 of c to line chart\n"),
    "combo_change_secondary": ("A6:C14", _INSERT, [{"key": "alt"}, "JC", _W, "C", {"wait": 2},
                                                   {"key": "tab"}, _W, {"key": "end"}, _W,
                                                   {"key": "tab"}, _W, {"picture": "cs1"},
                                                   {"key": "right"}, _W, {"picture": "cs2"},
                                                   {"key": "enter"}, {"wait": 2}],
                               "set chart type of series 2 of c to line chart\n"
                               "set axis group of series 2 of c to secondary axis\n"),
    # Line with Markers, the gallery's fourth item; the scatter gallery's second to fifth
    "line_markers": ("A1:B4", [*_LINE, *[{"key": "right"}] * 3, {"key": "enter"}], [],
                     "set chart type of c to line markers\n"),
    **{f"scatter_{name}": ("C1:D4", [*_SCATTER, *[{"key": "right"}] * k, {"key": "enter"}], [],
                           f"set chart type of c to xy scatter {mac}\n")
       for k, (name, mac) in enumerate([("smooth_markers", "smooth"),
                                        ("smooth", "smooth no markers"),
                                        ("lines_markers", "lines"),
                                        ("lines", "lines no markers")], start=1)},
})  # fmt: skip


def _other(kind: str) -> dict[str, tuple[str, list[object], list[object], str]]:
    """Gridlines (Add Chart Element > Gridlines: H, V, Z, each a toggle) and data labels on
    Insert > Chart's ``kind`` (``chart_template``'s case): horizontal gridlines are the vertical
    axis's, the category axis's in a bar chart. Labels on Windows only, their menu pictured."""
    cells, insert, item = chart_template.CASES[kind]
    if kind == "barChart_bar":  # the gallery's 2-D Bar row, a key at a time: it opens slowly
        insert = ["C1", {"wait": 3}, {"key": "down"}, _W, {"key": "down"}, _W, {"key": "enter"}]
    vertical, horizontal = ("cat", "val") if kind == "barChart_bar" else ("val", "cat")
    # the major gridlines Insert > Chart's chart shows: horizontal, vertical
    shown = {"barChart_bar": (False, True), "lineChart": (True, False),
             "scatterChart": (True, True)}  # fmt: skip
    cases: dict[str, tuple[str, list[object], list[object], str]] = {}
    if kind == "barChart_bar":  # its Gridlines menu's H and V are other letters: not yet known
        cases[f"{kind}_grid_z"] = (
            cells,
            insert,
            [*_ADD, "G", _W, "Z", _W],
            f"set has minor gridlines of {_axis(vertical)} to true\n",
        )
    elif kind != "pieChart":
        cases[f"{kind}_grid_h"] = (
            cells,
            insert,
            [*_ADD, "G", _W, "H", _W],
            f"set has major gridlines of {_axis(vertical)} to {str(not shown[kind][0]).lower()}\n",
        )
        cases[f"{kind}_grid_v"] = (
            cells,
            insert,
            [*_ADD, "G", _W, "V", _W],
            f"set has major gridlines of {_axis(horizontal)} to "
            f"{str(not shown[kind][1]).lower()}\n",
        )
        cases[f"{kind}_grid_z"] = (
            cells,
            insert,
            [*_ADD, "G", _W, "Z", _W],
            f"set has minor gridlines of {_axis(vertical)} to true\n",
        )
    second = {
        "barChart_bar": ("outside_end", "O"),
        "lineChart": ("right", "R"),
        "scatterChart": ("right", "R"),
        "pieChart": ("outside_end", "O"),
    }[kind]
    for name, letter in (("center", "C"), second):
        cases[f"{kind}_labels_{name}"] = (
            cells,
            insert,
            [*_ADD, "D", _W, {"picture": f"{kind.lower()}_d"}, letter, _W],
            "",
        )
    _MAC_ITEM.update(dict.fromkeys(cases, item))
    return cases


# the Mac's Insert > Chart item for a case not on a column chart
_MAC_ITEM = {"line_markers": "Line", **{c: "X Y (Scatter)" for c in CASES if "scatter_" in c}}
_BASE = f"{chart_template.SUITE}_series"


def _steps() -> dict[str, list[dict[str, object]]]:
    """Each case's keys, or its chart inserted by keys and the axis field set by ``chart_axis``."""
    steps: dict[str, list[dict[str, object]]] = {}
    for case, (cells, insert, keys, _) in CASES.items():
        after = [] if case in _FIELDS else keys
        steps[case] = [{"op": "press_keys", "sheet": "Data", "select": cells,
                        "keys": [{"key": "alt"}, "N", *insert, {"wait": 1}, *after]}]  # fmt: skip
        if case in _FIELDS:
            steps[case].append({"op": "chart_axis", "sheet": "Data", "chart": "Chart 1",
                                "group": "primary", **_FIELDS[case]})  # fmt: skip
    return steps


for _kind in ("barChart_bar", "lineChart", "scatterChart", "pieChart"):
    CASES.update(_other(_kind))
# the bar gallery's 2-D Bar row: its second and third items, Stacked and 100% Stacked Bar
_BAR_ROW = ["C1", {"wait": 3}, {"key": "down"}, _W, {"key": "down"}, _W]
CASES.update({
    "grouping_bar_stacked": ("A6:H14", [*_BAR_ROW, {"key": "right"}, _W, {"key": "enter"}], [],
                             "set chart type of c to bar stacked\n"),
    "grouping_bar_percent": ("A6:H14", [*_BAR_ROW, {"key": "right"}, _W, {"key": "right"}, _W,
                                        {"key": "enter"}], [],
                             "set chart type of c to bar stacked 100\n"),
})  # fmt: skip
_MAC_ITEM.update(dict.fromkeys(("grouping_bar_stacked", "grouping_bar_percent"), "Bar"))
# the series' Format Data Series pane (Format > Chart Elements, its seventh item by Down, then
# Format Selection), its Fill & Line tab, Fill, Vary colors by point
CASES["vary_colors"] = (
    "A1:B4", _INSERT, [{"key": "alt"}, _W, "J", _W, "A", _W, "E", _W,
                       *[x for _ in range(7) for x in ({"key": "down"}, _W)], {"key": "enter"}, _W,
                       {"key": "alt"}, _W, "J", _W, "A", _W, "M", {"wait": 2}, *_tabs(2),
                       {"key": "left"}, _W, {"key": "left"}, _W, {"key": "enter"}, _W, *_tabs(1),
                       {"key": "enter"}, _W, *_tabs(3), {"key": "space"}, _W, {"key": "escape"}],
    "set vary by categories of chart group 1 of c to true\n",
)  # fmt: skip
CASES["axis_val_format"] = (
    "A1:B4", _INSERT, [], f'set number format of tick labels of {_axis("val")} to "0.0"\n',
)  # fmt: skip
# the axis fields set on Windows by the job format's chart_axis (Excel's object model)
_FIELDS: dict[str, dict[str, object]] = {
    "axis_cat_date": {"axis": "category", "category_type": "time"},
    "axis_cat_reversed": {"axis": "category", "reverse_plot_order": True},
    "axis_val_min": {"axis": "value", "minimum_scale": 5},
    "axis_val_max": {"axis": "value", "maximum_scale": 30},
    "axis_val_major": {"axis": "value", "major_unit": 4},
    "axis_val_minor": {"axis": "value", "minor_unit": 1},
    "axis_val_format": {"axis": "value", "number_format": "0.0"},
}
# Move Chart > New sheet (Chart Design, V; the dialog's New sheet, Alt+S), a chart sheet "Chart1"
CASES["chart_sheet"] = (
    "A1:B4", _INSERT, [{"key": "alt"}, "JC", _W, "V", {"wait": 2}, {"picture": "move"},
                       {"chord": ["alt", "s"]}, _W, {"key": "enter"}, {"wait": 2}],
    'chart location c where location as new sheet name "Chart1"\n',
)  # fmt: skip
# the folder Excel saved the workbook in (x15ac:absPath), left out of what is recorded
_ABS_PATH = re.compile(r'(?<=<x15ac:absPath url=")[^"]*')
_SHEET_PARTS = re.compile(
    r"xl/chartsheets/.*|xl/workbook\.xml|xl/_rels/workbook\.xml\.rels|docProps/app\.xml"
)


def _records(data: bytes) -> list[list[str]]:
    """As ``chart_template`` records, and for a workbook with a chart sheet its workbook part,
    relationships and chart sheet parts whole (the folder it was saved in left out)."""
    out = chart_template.records(data)
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = z.namelist()
        if any(n.startswith("xl/chartsheets/") for n in names):
            out += [["part", n, _one_line(_ABS_PATH.sub("", z.read(n).decode("utf-8")))]
                    for n in sorted(names) if _SHEET_PARTS.fullmatch(n)]  # fmt: skip
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = f"{SUITE}: insert a column chart, change one feature by the ribbon, save a copy"
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / "base.xlsx"
    path.write_bytes(chart_template.base(_BASE))
    return apply_job.write(job_id, out, purpose, _steps(), path)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/chart_features.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of the base (capture/chart_template.py's",
        "  seven-series suite), inserts a clustered column chart and changes one feature by the",
        "  Chart Design tab's key tips (press_keys), and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/chart_features.py", method, job, result, _steps(),
                          _records, refusals=True)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/chart_features.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, (cells, _, _, statements)) in enumerate(CASES.items()):
        if not statements:  # no object model route on the Mac
            continue
        src = CONTAINER / f"xlio_{SUITE}_in{k}.xlsx"
        out = CONTAINER / f"xlio_{SUITE}_out{k}.xlsx"
        src.write_bytes(chart_template.base(_BASE))
        out.unlink(missing_ok=True)
        try:
            chart_template._open(src, cells)
            chart_template._run(
                'tell application "System Events" to tell process "Microsoft Excel"\n'
                f"click menu item {_quoted(_MAC_ITEM.get(case, 'Column'))} of "
                f"{chart_template._CHART}\nend tell\ndelay 2"
            )
            if not chart_template._charts():  # a gallery: its first item
                chart_template._run('tell application "System Events" to key code 36\ndelay 2')
            chart_template._run('tell application "Microsoft Excel"\n'
                                "set c to chart of chart object 1 of active sheet\n"
                                f"{statements}end tell\ndelay 1")  # fmt: skip
            chart_template._run(
                'tell application "Microsoft Excel" to save workbook as active workbook '
                f"filename {_quoted(str(out))} file format workbook normal file format"
            )
            lines += ["\t".join([case, *r]) for r in _records(out.read_bytes())]
        except RuntimeError as e:
            lines.append("\t".join([case, "refused", "", _one_line(str(e))[:1500]]))
        finally:
            chart_template._close(src, out)
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
    method = (
        "the base (capture/chart_template.py's seven-series suite) opened, a clustered column "
        "chart inserted by the menu bar's Insert > Chart > Column through System Events, one "
        "feature changed through AppleScript's object model of the chart, and an .xlsx copy saved"
    )
    head = [f"# suite: {SUITE} (capture/chart_features.py mac); Excel {excel_version()} for Mac",
            f"# {edition_line()}", f"# method: {method}", "case\tkind\tindex\txml"]  # fmt: skip
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
