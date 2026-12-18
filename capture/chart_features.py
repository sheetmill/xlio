"""What Excel writes when a person changes a feature of a chart it inserted: xlio's chart setters.

    uv run python -m capture.chart_features write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.chart_features read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.chart_features mac                      # <suite>.tsv

Each case (``CASES``) opens the base of ``chart_template``'s seven-series suite, inserts a
clustered column chart over a range (``A1:B4``, one series and no legend; ``A6:H14``, seven
series and a legend on the right) as ``chart_template`` does, makes one change, and saves an
``.xlsx`` copy. On Windows by the Chart Design tab's key tips (``press_keys``: Alt, JC, then Add
Chart Element, A, and its menus); on the Mac, whose menu bar has no Add Chart Element, through
AppleScript's object model of the chart (``has legend``, ``position of legend object``; its ``set
chart element``, Add Chart Element's command, is not understood there). Recorded per
case as for ``chart_template``. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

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
# case: the range the chart is inserted over, the Windows keys after it, the Mac's statements
CASES: dict[str, tuple[str, list[object], str]] = {
    **{f"legend_{pos}": ("A1:B4", [{"key": "alt"}, "JC", {"wait": 1}, "A", {"wait": 1}, "L",
                                    {"wait": 1}, letter, {"wait": 1}],
                         "set has legend of c to true\nset position of legend object of c to "
                         f"legend position {_MAC_LEGEND[pos]}\n")
       for pos, letter in _LEGEND.items() if pos != "none"},
    "legend_none": ("A6:H14", [{"key": "alt"}, "JC", {"wait": 1}, "A", {"wait": 1}, "L",
                               {"wait": 1}, "N", {"wait": 1}],
                    "set has legend of c to false\n"),
}  # fmt: skip
_BASE = f"{chart_template.SUITE}_series"


def _steps() -> dict[str, list[dict[str, object]]]:
    return {
        case: [{"op": "press_keys", "sheet": "Data", "select": cells,
                "keys": [{"key": "alt"}, "N", *_INSERT, {"wait": 1}, *keys]}]
        for case, (cells, keys, _) in CASES.items()
    }  # fmt: skip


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
                          chart_template.records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/chart_features.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, (cells, _, statements)) in enumerate(CASES.items()):
        src = CONTAINER / f"xlio_{SUITE}_in{k}.xlsx"
        out = CONTAINER / f"xlio_{SUITE}_out{k}.xlsx"
        src.write_bytes(chart_template.base(_BASE))
        out.unlink(missing_ok=True)
        try:
            chart_template._open(src, cells)
            chart_template._run(
                'tell application "System Events" to tell process "Microsoft Excel"\n'
                f'click menu item "Column" of {chart_template._CHART}\nend tell\ndelay 2'
            )
            chart_template._run('tell application "Microsoft Excel"\n'
                                "set c to chart of chart object 1 of active sheet\n"
                                f"{statements}end tell\ndelay 1")  # fmt: skip
            chart_template._run(
                'tell application "Microsoft Excel" to save workbook as active workbook '
                f"filename {_quoted(str(out))} file format workbook normal file format"
            )
            lines += ["\t".join([case, *r]) for r in chart_template.records(out.read_bytes())]
        except RuntimeError as e:
            lines.append("\t".join([case, "refused", "", _one_line(str(e))[:300]]))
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
