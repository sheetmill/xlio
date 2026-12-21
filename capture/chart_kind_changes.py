"""What Excel writes when a person changes an area, doughnut, radar or stock chart it inserted.

    uv run python -m capture.chart_kind_changes write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.chart_kind_changes read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.chart_kind_changes mac                      # <suite>.tsv
    uv run python -m capture.chart_kind_changes labels_write JOB_ID OUT_DIR  # chart_kind_labels
    uv run python -m capture.chart_kind_changes labels_read JOB_DIR RESULT_DIR
    uv run python -m capture.chart_kind_changes labels_mac

Each case opens the base of capture ``chart_kinds`` with seven series added (``A6:H14``, as
``chart_template_series`` has them), inserts one of the four kinds as ``chart_kinds`` does, makes
one change and saves an ``.xlsx`` copy (``CASES``): a legend at the bottom, a typed title, the
horizontal gridlines toggled (not on the doughnut, which has no axes); or the chart inserted over
seven series instead (``_7``: how Excel formats a series by its position), the area gallery's
stacked item (``area_stacked``), and a pie made a doughnut by Change Chart Type (``pie_doughnut``).
On Windows by the Chart Design tab's key tips, as ``chart_features`` makes the same changes; on the
Mac by AppleScript's object model of the chart, its doughnut the Pie item's chart given the type
``doughnut`` first, and its stacked area the Area item's chart given the type ``area stacked``. The
suite ``chart_kind_labels`` (``LABELS``) shows each kind's data labels by Add Chart Element > Data
Labels > Show, or shows them and takes them away by None (the Mac: each series' ``has data
labels``). Recorded per case as for ``chart_template``. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import datetime
import io
from pathlib import Path

from capture import apply_job, chart_template, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _quoted

SUITE = "chart_kind_changes"
_W = {"wait": 1}
# a submenu: one second was not always enough for its key tips; on Windows the stock chart's
# typed title still lost its text in the recording (the keys' timing, not Excel refusing)
_W2 = {"wait": 2}
_ADD = [{"key": "alt"}, "JC", _W, "A", _W]  # Chart Design > Add Chart Element
_VAL = "(get axis c axis type value axis which axis primary axis)"
# a change: the Windows keys once the chart is inserted, and the Mac's statements on its chart c
_CHANGES: dict[str, tuple[list[object], str]] = {
    "legend_b": ([*_ADD, "L", _W2, "B", _W],
                 "set has legend of c to true\nset position of legend object of c to "
                 "legend position bottom\n"),
    "title": ([*_ADD, "C", _W2, "A", _W2, "Sales", {"key": "enter"}, _W],
              'set has title of c to true\nset chart title text of chart title of c to "Sales"\n'),
    "grid": ([*_ADD, "G", _W2, "H", _W],
             f"set has major gridlines of {_VAL} to not (has major gridlines of {_VAL})\n"),
}  # fmt: skip
_MAC_TYPE = {"doughnutChart": "doughnut"}
# case: the kind, the cells, the Windows insert keys (after Alt, N) and keys after, and the
# Mac's statements
CASES: dict[str, tuple[str, str, list[object], list[object], str]] = {}
for _kind, (_cells, _insert, _) in chart_template.KINDS.items():
    for _name, (_keys, _mac) in _CHANGES.items():
        if not (_kind == "doughnutChart" and _name == "grid"):
            CASES[f"{_kind}_{_name}"] = (_kind, _cells, _insert, _keys, _mac)
    if _kind != "stockChart":
        CASES[f"{_kind}_7"] = (_kind, "A6:H14", _insert, [], "")
_AREA = chart_template.KINDS["areaChart"][1]
# a pie made a doughnut: Change Chart Type (Chart Design, C), its subtypes' row by two Tabs, the
# last of them; the Mac's doughnut is made so in every case
_PIE = chart_template.CASES["pieChart"][1]
CASES["pie_doughnut"] = ("pieChart", "A1:B4", _PIE, [{"key": "alt"}, "JC", _W, "C", {"wait": 3},
                                                     {"key": "tab"}, _W, {"key": "tab"}, _W,
                                                     {"key": "end"}, _W, {"key": "enter"}, _W2],
                         "set chart type of c to doughnut\n")  # fmt: skip
CASES["area_stacked"] = ("areaChart", "A1:B4", [*_AREA[:-1], {"key": "right"}, _W, _AREA[-1]], [],
                         "set chart type of c to area stacked\n")  # fmt: skip


# The suite chart_kind_labels: Add Chart Element > Data Labels > Show (S) on each kind, and Show
# then None (N); on the Mac each series' data labels shown, or shown and taken away again
LABELS_SUITE = "chart_kind_labels"
_SHOW = [*_ADD, "D", {"wait": 3}, "S", _W2]
_SHOWN = (
    "repeat with k from 1 to (count of series of c)\n"
    "set has data labels of series k of c to true\nend repeat\n"
)
LABELS: dict[str, tuple[str, str, list[object], list[object], str]] = {}
for _kind, (_cells, _insert, _) in chart_template.KINDS.items():
    LABELS[f"{_kind}_show"] = (_kind, _cells, _insert, _SHOW, _SHOWN)
    LABELS[f"{_kind}_none"] = (_kind, _cells, _insert, [*_SHOW, *_ADD, "D", _W2, "N", _W],
                               _SHOWN + _SHOWN.replace("to true", "to false"))  # fmt: skip
_SUITES = {SUITE: CASES, LABELS_SUITE: LABELS}


def base() -> bytes:
    """``chart_kinds``' base with ``chart_template_series``' seven series in rows 6 to 14."""
    import openpyxl

    book = openpyxl.load_workbook(io.BytesIO(chart_template.base("chart_kinds")))
    series = openpyxl.load_workbook(io.BytesIO(chart_template.base("chart_template_series")))
    for row in series["Data"].iter_rows(min_row=6, max_row=14, max_col=8):
        for cell in row:
            book["Data"].cell(cell.row, cell.column, cell.value)
    out = io.BytesIO()
    book.save(out)
    return out.getvalue()


def _steps(suite: str = SUITE) -> dict[str, list[dict[str, object]]]:
    return {case: [{"op": "press_keys", "sheet": "Data", "select": cells,
                    "keys": [{"key": "alt"}, "N", *insert, {"wait": 2}, *keys]}]
            for case, (_, cells, insert, keys, _) in _SUITES[suite].items()}  # fmt: skip


def windows_write(job_id: str, out: Path, suite: str = SUITE) -> Path:
    """The Windows job's folder."""
    purpose = f"{suite}: insert a chart of another kind, change one feature by the ribbon, save"
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / "base.xlsx"
    path.write_bytes(base())
    return apply_job.write(job_id, out, purpose, _steps(suite), path)


def windows_read(job: Path, result: Path, suite: str = SUITE) -> Path:
    """``tests/captures/windows/chart_kind_changes.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of the base",
        "  (capture/chart_kind_changes.py), inserts a chart by the Insert tab's key tips and",
        "  changes one feature by the Chart Design tab's key tips (press_keys), and saves an",
        "  .xlsx copy",
    ]
    return apply_job.read(suite, "capture/chart_kind_changes.py", method, job, result,
                          _steps(suite), chart_template.records, refusals=True)  # fmt: skip


def mac(suite: str = SUITE) -> Path:
    """The Mac capture: ``tests/captures/chart_kind_changes.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, (kind, cells, _, _, statements)) in enumerate(_SUITES[suite].items()):
        src = CONTAINER / f"xlio_{suite}_in{k}.xlsx"
        out = CONTAINER / f"xlio_{suite}_out{k}.xlsx"
        src.write_bytes(base())
        out.unlink(missing_ok=True)
        item = chart_template.CASES[kind][2]
        typed = f"set chart type of c to {_MAC_TYPE[kind]}\n" if kind in _MAC_TYPE else ""
        try:
            chart_template._open(src, cells)
            chart_template._run(
                'tell application "System Events" to tell process "Microsoft Excel"\n'
                f"click menu item {_quoted(item)} of {chart_template._CHART}\nend tell\ndelay 2"
            )
            if not chart_template._charts():  # a gallery: its first item
                chart_template._run('tell application "System Events" to key code 36\ndelay 2')
            chart_template._run('tell application "Microsoft Excel"\n'
                                "set c to chart of chart object 1 of active sheet\n"
                                f"{typed}{statements}end tell\ndelay 1")  # fmt: skip
            chart_template._run(
                'tell application "Microsoft Excel" to save workbook as active workbook '
                f"filename {_quoted(str(out))} file format workbook normal file format"
            )
            lines += ["\t".join([case, *r]) for r in chart_template.records(out.read_bytes())]
        except RuntimeError as e:
            lines.append("\t".join([case, "refused", "", _one_line(str(e))[:1500]]))
        finally:
            chart_template._close(src, out)
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
    method = (
        "the base (capture/chart_kind_changes.py) opened, a chart inserted by the menu bar's "
        "Insert > Chart through System Events, one feature changed through AppleScript's object "
        "model of the chart, and an .xlsx copy saved"
    )
    head = [f"# suite: {suite} (capture/chart_kind_changes.py mac); "
            f"Excel {excel_version()} for Mac, en_US",
            edition_line(), f"# captured: {datetime.date.today()}; method: {method}",
            "case\tkind\tindex\txml"]  # fmt: skip
    path = CAPTURES / f"{suite}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "labels_write": (lambda j, o: windows_write(j, o, LABELS_SUITE), ["job_id", "out:path"],
                         "the labels suite's Windows job"),
        "labels_read": (lambda j, r: windows_read(j, r, LABELS_SUITE),
                        ["job:path", "result:path"], "read the labels suite's result"),
        "labels_mac": (lambda: mac(LABELS_SUITE), [], "the labels suite on the Mac"),
    })  # fmt: skip
