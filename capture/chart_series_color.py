"""What each of Excel's commands colors of a line or scatter series: its line, markers or both.

    uv run python -m capture.chart_series_color write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.chart_series_color read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.chart_series_color mac                      # <suite>.tsv

Five charts (``CHARTS``): a line without markers and with them, and a scatter of markers alone,
of a line and markers, and of a line alone. Each in three forms (``FORMS``): ``styled``, inserted by
Excel as ``chart_features`` does, with its style part; ``plain``, the part ``chart_features``
recorded of it, put in a workbook without a style part (``Sheet.add_chart``), its colors written
out; and ``bare``, the same without the series' own colors, which Excel then draws in its automatic
ones. ``red``: the plain form with every color of the series FF0000, to be set back. A case
(``CASES``) is a form of a chart and a command on its first series. On Windows by keys: Format >
Shape Outline or Shape Fill, a theme color (the third row down, the first column) or Automatic;
the Format Data Series pane's Line, and its Marker half's Fill and Border, given that color or set
to Automatic; and Reset to Match Style. On the Mac by AppleScript's object model: the colors of the
series' line format, fill format and border, of its marker's background and foreground, and each
color index automatic. Recorded: the chart's part, whole. Two cases' keys landed elsewhere in the
pane than on the marker's Fill, which an earlier case had left open, and record nothing of it
(``MISSED``). Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import datetime
import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, chart_features, chart_format, chart_template, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _quoted

SUITE = "chart_series_color"
# chart: the case of chart_features that inserts it (chart_template's for the two defaults)
CHARTS = {"line": "lineChart", "line_markers": "line_markers", "scatter": "scatterChart",
          "scatter_lines_markers": "scatter_lines_markers",
          "scatter_lines": "scatter_lines"}  # fmt: skip
FORMS = ("styled", "plain", "bare", "red")
_BASE = f"{chart_template.SUITE}_series"
PART = "xl/charts/chart1.xml"
_SER = re.compile(r"<c:ser>.*</c:ser>", re.S)
_FILL = re.compile(r"<a:solidFill>.*?</a:solidFill>")


def part(chart: str, form: str) -> str:
    """The chart's part in a form, from the part Excel for Windows wrote inserting it."""
    inserted = CHARTS[chart]
    template = chart_template.DATA / inserted / "chart.xml"
    if template.exists():
        xml = template.read_text("utf-8")
    else:
        rows = (CAPTURES / "windows" / f"{chart_features.SUITE}.tsv").read_text("utf-8").split("\n")
        (xml,) = [r[3] for line in rows
                  if (r := line.split("\t"))[:3] == [inserted, "part", PART]]  # fmt: skip
        xml = xml.replace("\\r\\n", "\r\n")

    def changed(found: re.Match[str]) -> str:
        ser = found[0]
        if form == "red":
            return _FILL.sub('<a:solidFill><a:srgbClr val="FF0000"/></a:solidFill>', ser)
        if form == "bare":  # a scatter's line of none is what makes it markers alone
            none = '<c:spPr><a:ln w="28575"><a:noFill/></a:ln></c:spPr>'
            ser = re.sub(r"(<c:size [^>]*/>)<c:spPr>.*?</c:spPr>", r"\1", ser)
            return re.sub(r"(</c:tx>)<c:spPr>(.*?)</c:spPr>",
                          lambda m: m[1] + (none if "noFill" in m[2] else ""), ser)  # fmt: skip
        return ser

    return _SER.sub(changed, xml)


def base(chart: str, form: str) -> bytes:
    """The workbook a case opens: without the chart where Excel inserts it (``styled``)."""
    import xlio
    import xlio.edit

    data = chart_template.base(_BASE)
    if form == "styled":
        return data
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        anchor = xlio.Anchor("twoCell", from_=xlio.Marker(5, 0, 1, 0), to=xlio.Marker(12, 0, 15, 0))
        box = xlio.edit.DrawingBox(anchor, 0, 0, 0, 0)
        package.sheet("Data").add_chart(part(chart, form).encode(), box=box)
        package.save_to(out)
    return out.getvalue()


_S = "series 1 of c"
_GREEN = "{0, 176, 80}"
# the Mac's commands: a color, or (``_auto``) the automatic one
MAC_COLORS = {
    "line": f"set fore color of (line format of chart format of {_S}) to {_GREEN}\n",
    "fill": f"set fore color of (fill format of chart format of {_S}) to {_GREEN}\n",
    "border": f"set color of border of {_S} to {_GREEN}\n",
    "back": f"set marker background color of {_S} to {_GREEN}\n",
    "fore": f"set marker foreground color of {_S} to {_GREEN}\n",
}
MAC_AUTO = {
    "border_auto": f"set color index of border of {_S} to color index automatic\n",
    "back_auto": f"set marker background color index of {_S} to color index automatic\n",
    "fore_auto": f"set marker foreground color index of {_S} to color index automatic\n",
}
MAC_AUTO["all_auto"] = "".join(MAC_AUTO.values())


def _cases(colors: list[str], autos: list[str]) -> dict[str, tuple[str, str, str]]:
    """Case: its chart, its form and its command (``saved``: opened and saved alone)."""
    out = {}
    for chart in CHARTS:
        for form in FORMS:
            for command in ["saved", *(autos if form == "red" else colors)]:
                out[f"{chart}_{form}_{command}"] = (chart, form, command)
    return out


MAC = _cases(list(MAC_COLORS), list(MAC_AUTO))


def records(data: bytes) -> list[list[str]]:
    """The copy's chart part, whole."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return [["part", PART, _one_line(z.read(PART).decode())]]


def mac() -> Path:
    """The Mac capture: ``tests/captures/chart_series_color.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, (chart, form, command)) in enumerate(MAC.items()):
        src = CONTAINER / f"xlio_{SUITE}_in{k}.xlsx"
        out = CONTAINER / f"xlio_{SUITE}_out{k}.xlsx"
        src.write_bytes(base(chart, form))
        out.unlink(missing_ok=True)
        statements = (MAC_COLORS | MAC_AUTO).get(command, "")
        try:
            chart_template._open(src, "A1" if form != "styled" else _cells(chart))
            if form == "styled":
                item = "Line" if chart.startswith("line") else "X Y (Scatter)"
                chart_template._run(
                    'tell application "System Events" to tell process "Microsoft Excel"\n'
                    f"click menu item {_quoted(item)} of {chart_template._CHART}\nend tell\ndelay 2"
                )
                if not chart_template._charts():  # a gallery: its first item
                    chart_template._run('tell application "System Events" to key code 36\ndelay 2')
                if CHARTS[chart] in chart_features.CASES:
                    statements = chart_features.CASES[CHARTS[chart]][3] + statements
            chart_template._run('tell application "Microsoft Excel"\n'
                                "set c to chart of chart object 1 of active sheet\n"
                                f"{statements}end tell\ndelay 1")  # fmt: skip
            chart_template._run(
                'tell application "Microsoft Excel" to save workbook as active workbook '
                f"filename {_quoted(str(out))} file format workbook normal file format"
            )
            lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
        except RuntimeError as e:
            lines.append("\t".join([case, "refused", "", _one_line(str(e))[:1500]]))
        finally:
            chart_template._close(src, out)
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    method = (
        "a line or scatter chart inserted by the menu bar's Insert > Chart, or put in the workbook "
        "without a style part, its first series given a color or its automatic one through "
        "AppleScript's object model, and an .xlsx copy saved"
    )
    head = [f"# suite: {SUITE} (capture/chart_series_color.py mac); "
            f"Excel {excel_version()} for Mac, en_US",
            edition_line(), f"# captured: {datetime.date.today()}; method: {method}",
            "\t".join(apply_job.COLUMNS)]  # fmt: skip
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


def _cells(chart: str) -> str:
    return "A1:B4" if chart.startswith("line") else "C1:D4"


_W = chart_format._W
_TAB = chart_format._TAB
_times = chart_format._times
_ENTER = {"key": "enter"}
# a theme color: the menu's third row down, first column
_PICK = [*_times("down", 3), _ENTER, _W]
_OUTLINE: list[object] = [*_TAB, "SO", {"wait": 2}]
_FILLS: list[object] = [*_TAB, "SF", {"wait": 2}]
_BACK: dict[str, object] = {"chord": ["shift", "tab"]}
# the Format Data Series pane at its first icon, Fill & Line; and closed by its own menu
_PANE: list[object] = [*_TAB, "M", {"wait": 2}, *_times("tab", 2), *_times("left", 2), _ENTER, _W]
_CLOSE: list[object] = [{"picture": "pane"}, {"chord": ["ctrl", "space"]}, _W, "c", _W]
# its Line half: the Line section's buttons (No, Solid, Gradient line, Automatic), then Color
_LINE = [*_PANE, *_times("tab", 3)]
# its Marker half: the Border section's buttons; the Fill section above it is closed when Excel
# starts and stays as left, so a case that opens it closes it again
_BORDER = [*_PANE, *_times("tab", 1), *_times("right", 1), _ENTER, _W, *_times("tab", 1)]
_MARKER_FILL = [*_BORDER, _BACK, _W, _BACK, _W, _ENTER, _W, *_times("tab", 1)]
_COLOR = [*_times("tab", 1), _ENTER, _W, *_PICK]
_AUTO = [*_times("down", 2), *_CLOSE]  # from Solid line
_AUTO_FILL = [*_times("down", 4), {"picture": "fill"}, _BACK, _W, _ENTER, _W, *_CLOSE]
# after its color the focus is on the fill's transparency, four controls past the section's title
_SHUT = [{"picture": "fill"}, *[_BACK, _W] * 4, _ENTER, _W]
# the Windows commands on the series, chosen in Format > Chart Elements
WINDOWS_COLORS: dict[str, list[object]] = {
    "outline": [*_OUTLINE, *_PICK],
    "fill": [*_FILLS, *_PICK],
    "both": [*_OUTLINE, *_PICK, *_FILLS, *_PICK],
    "pane_line": [*_LINE, *_COLOR, *_CLOSE],
    "pane_border": [*_BORDER, *_COLOR, *_CLOSE],
    "pane_fill": [*_MARKER_FILL, *_COLOR, *_SHUT, *_CLOSE],
}
WINDOWS_AUTO: dict[str, list[object]] = {
    "outline_auto": [*_OUTLINE, "A", _W],
    "fill_auto": [*_FILLS, "A", _W],
    "reset": [*_TAB, "V", _W],
    "pane_line_auto": [*_LINE, *_AUTO],
    "pane_border_auto": [*_BORDER, *_AUTO],
    "pane_fill_auto": [*_MARKER_FILL, *_AUTO_FILL],
    # Shape Outline's color, then the pane's line and border each back to Automatic
    "colored_auto": [k for k in [*_OUTLINE, *_PICK, *_LINE, *_AUTO, *_BORDER, *_AUTO]
                     if not (isinstance(k, dict) and "picture" in k)],
}  # fmt: skip
_WINDOWS: dict[str, str] = {
    "line_styled": "saved outline fill",
    "line_bare": "saved outline",
    "line_red": "pane_line_auto reset",
    "line_markers_styled": "saved outline fill both pane_line pane_border colored_auto",
    "line_markers_plain": "outline fill",
    "line_markers_bare": "saved outline fill both",
    "line_markers_red": "outline_auto fill_auto reset pane_line_auto pane_border_auto "
                        "pane_fill_auto",
    "scatter_styled": "saved outline fill both pane_border pane_fill",
    "scatter_plain": "outline fill",
    "scatter_bare": "saved outline fill both",
    "scatter_red": "reset pane_border_auto pane_fill_auto",
    "scatter_lines_markers_styled": "outline fill pane_fill",
}  # fmt: skip
WINDOWS = {
    f"{name}_{command}": (name.rpartition("_")[0], name.rpartition("_")[2], command)
    for name, commands in _WINDOWS.items()
    for command in commands.split()
}


MISSED = ("scatter_styled_pane_fill", "scatter_red_pane_fill_auto")


def _steps() -> dict[str, list[dict[str, object]]]:
    """Each case's chart inserted by keys, or selected, its first series chosen, then its keys."""
    out: dict[str, list[dict[str, object]]] = {}
    inserts = chart_template.CASES | {c: v[:2] for c, v in chart_features.CASES.items()}
    for case, (chart, form, command) in WINDOWS.items():
        first = ([{"key": "alt"}, "N", *inserts[CHARTS[chart]][1], {"wait": 3}] if form == "styled"
                 else [{"chord": ["ctrl", "alt", "5"]}, _W])  # fmt: skip
        keys = (WINDOWS_COLORS | WINDOWS_AUTO).get(command, [])
        if keys:  # after the chart's other elements: a scatter chart has gridlines both ways
            at = 7 if chart.startswith("line") else 8
            keys = [*_TAB, "E", _W, *_times("down", at), _ENTER, _W, *keys]
            keys = [
                {"picture": f"{case.replace('_', '')}{k['picture']}"}
                if isinstance(k, dict) and "picture" in k
                else k
                for k in keys
            ]
        picture = {"picture": case.replace("_", "")}
        cells = _cells(chart) if form == "styled" else "A20"
        out[case] = [{"op": "press_keys", "sheet": "Data", "select": cells,
                      "keys": [*first, *keys, picture, {"key": "escape"}]}]  # fmt: skip
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (f"{SUITE}: give a chart's line or scatter series a color, or its automatic one, by "
               "the ribbon's keys, and save an .xlsx copy")  # fmt: skip
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    paths = {}
    for case, (chart, form, _) in WINDOWS.items():
        paths[case] = folder / f"{case}.xlsx"
        paths[case].write_bytes(base(chart, form))
    return apply_job.write(job_id, out, purpose, _steps(), paths, seconds=3600)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/chart_series_color.tsv`` and its job."""
    method = [
        "method: the job beside this file inserts a chart by keys, or opens one put in the",
        "  workbook without a style part (capture/chart_series_color.py), gives its first",
        "  series a color or its automatic one by the ribbon's key tips and the Format pane,",
        "  and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/chart_series_color.py", method, job, result, _steps(),
                          records, refusals=True)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
