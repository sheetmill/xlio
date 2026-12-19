"""What Excel leaves of a bar or area series' fill set back to automatic beside a style part.

    uv run python -m capture.chart_fill_auto write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.chart_fill_auto read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.chart_fill_auto mac                      # <suite>.tsv

Excel inserts a clustered column chart of one series or of two, as ``chart_template`` does, with
its style part; for an area chart its type is then changed (on Windows by Chart Design > Change
Chart Type, on the Mac by ``chart type``). Of its first series, or of the second (``CHARTS``), a
case saves it so (``saved``), fills it (``fill``: Format > Shape Fill, a theme color; the Mac's
``fore color`` of the series' fill format), or fills it and then sets it back (``auto``: the Format
Data Series pane's Fill > Automatic; the Mac's ``color index`` of its interior). ``outlined``
gives it an outline first. Recorded: the chart's part, whole. Nothing here drives Excel unless told
to.
"""

from __future__ import annotations

import datetime
import io
import zipfile
from pathlib import Path

from capture import apply_job, chart_format, chart_template, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _quoted

SUITE = "chart_fill_auto"
PART = "xl/charts/chart1.xml"
# chart: its cells, its series, the Downs to that series in Chart Elements
CHARTS = {"column": ("A1:B4", 1, 7), "second": ("A6:C14", 2, 9), "area": ("A1:B4", 1, 7)}
COMMANDS = ("saved", "fill", "auto", "outlined_auto")
CASES = {f"{chart}_{command}": (chart, command) for chart in CHARTS for command in COMMANDS
         if (chart, command) != ("area", "outlined_auto")}  # past a step's time  # fmt: skip


def records(data: bytes) -> list[list[str]]:
    """The copy's chart part, whole."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return [["part", PART, _one_line(z.read(PART).decode())]]


def _said(chart: str, command: str) -> str:
    """The Mac's statements on the chart ``c``."""
    s = f"series {CHARTS[chart][1]} of c"
    out = "set chart type of c to area chart\n" if chart == "area" else ""
    if command.startswith("outlined"):
        out += f"set color of border of {s} to {{0, 176, 80}}\n"
    if command != "saved":
        out += f"set fore color of (fill format of chart format of {s}) to {{255, 0, 0}}\n"
    if command.endswith("auto"):
        out += f"set color index of interior object of {s} to color index automatic\n"
    return out


def mac() -> Path:
    """The Mac capture: ``tests/captures/chart_fill_auto.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, (chart, command)) in enumerate(CASES.items()):
        src = CONTAINER / f"xlio_{SUITE}_in{k}.xlsx"
        out = CONTAINER / f"xlio_{SUITE}_out{k}.xlsx"
        src.write_bytes(_base())
        out.unlink(missing_ok=True)
        try:
            chart_template._open(src, CHARTS[chart][0])
            chart_template._run(
                'tell application "System Events" to tell process "Microsoft Excel"\n'
                f'click menu item "Column" of {chart_template._CHART}\nend tell\ndelay 2'
            )
            if not chart_template._charts():  # a gallery: its first item
                chart_template._run('tell application "System Events" to key code 36\ndelay 2')
            chart_template._run('tell application "Microsoft Excel"\n'
                                "set c to chart of chart object 1 of active sheet\n"
                                f"{_said(chart, command)}end tell\ndelay 1")  # fmt: skip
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
        "a column chart inserted by the menu bar's Insert > Chart, made an area chart where the "
        "case names one, a series of it filled and set back to automatic through AppleScript's "
        "object model, and an .xlsx copy saved"
    )
    head = [f"# suite: {SUITE} (capture/chart_fill_auto.py mac); "
            f"Excel {excel_version()} for Mac, en_US",
            edition_line(), f"# captured: {datetime.date.today()}; method: {method}",
            "\t".join(apply_job.COLUMNS)]  # fmt: skip
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


def _base() -> bytes:
    return chart_template.base(f"{chart_template.SUITE}_series")


_W = chart_format._W
_times = chart_format._times
_ENTER = {"key": "enter"}
_PICK = [*_times("down", 3), _ENTER, _W]  # the menu's third row down, first column
# Change Chart Type: its list of types by Tab, Area four below Column
_AREA = [{"key": "alt"}, "JC", _W, "C", {"wait": 2}, {"key": "tab"}, _W, *_times("down", 4),
         {"picture": "type"}, _ENTER, {"wait": 2}]  # fmt: skip


def _automatic(opened: bool) -> list[object]:
    """Format Selection's pane: Fill & Line, Fill, from Solid fill down to Automatic; closed.

    The Fill section, closed when Excel starts, stays open from one workbook to the next.
    """
    section = [] if opened else [_ENTER, _W]
    return [*chart_format._TAB, "M", {"wait": 2}, *_times("tab", 2), *_times("left", 2), _ENTER, _W,
            *_times("tab", 1), *section, *_times("tab", 1), *_times("down", 4), {"picture": "auto"},
            {"chord": ["ctrl", "space"]}, _W, "c", _W]  # fmt: skip


def _steps() -> dict[str, list[dict[str, object]]]:
    out: dict[str, list[dict[str, object]]] = {}
    opened = False
    for case, (chart, command) in CASES.items():
        cells, _, downs = CHARTS[chart]
        insert = chart_template.CASES["barChart_col"][1]
        keys: list[object] = [{"key": "alt"}, "N", *insert, {"wait": 3}]
        if chart == "area":
            keys += _AREA
        if command != "saved":
            keys += [*chart_format._TAB, "E", _W, *_times("down", downs), _ENTER, _W]
        if command.startswith("outlined"):
            keys += [*chart_format._TAB, "SO", {"wait": 2}, *_PICK]
        if command != "saved":
            keys += [*chart_format._FILL, *_PICK]
        if command.endswith("auto"):
            keys += _automatic(opened)
            opened = True
        name = case.replace("_", "")
        keys = [{"picture": f"{name}{k['picture']}"} if isinstance(k, dict) and "picture" in k
                else k for k in keys]  # fmt: skip
        out[case] = [{"op": "press_keys", "sheet": "Data", "select": cells,
                      "keys": [*keys, {"picture": name}, {"key": "escape"}]}]  # fmt: skip
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = f"{SUITE}: fill a bar or area series and set it back, and save an .xlsx copy"
    path = out / f"{job_id}.base.xlsx"
    path.write_bytes(_base())
    return apply_job.write(job_id, out, purpose, _steps(), path)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/chart_fill_auto.tsv`` and its job."""
    method = [
        "method: the job beside this file inserts a column chart by keys into a copy of",
        "  capture/chart_template.py's seven-series workbook, makes it an area chart where the",
        "  case names one, fills a series by Shape Fill and sets it back in the Format pane",
        "  (capture/chart_fill_auto.py), and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/chart_fill_auto.py", method, job, result, _steps(),
                          records, refusals=True)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
