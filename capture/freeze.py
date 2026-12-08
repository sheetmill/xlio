"""What Excel writes in a sheet's view when it freezes panes, from the sheet scrolled to A1.

    uv run python -m capture.freeze write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.freeze read JOB_DIR RESULT_DIR  # .../windows/freeze.tsv
    uv run python -m capture.freeze mac                      # tests/captures/freeze.tsv

Each case's base (XlsxWriter's, sheet ``Data``, numbers in A1:F20) is plain, has B5 selected,
is frozen at B2 already, or is split; each case freezes ``rows`` rows and ``columns`` columns, or
unfreezes (0 and 0). On Windows through the job format's ``freeze_panes`` (the sheet activated,
panes unfrozen, the window scrolled to A1, ``SplitColumn`` and ``SplitRow`` set, then
``FreezePanes``), an operation of the format's version after the one ``capture/apply_job.py``
cites; on the Mac the same through AppleScript (the active window's ``freeze panes`` off,
``scroll row`` and ``scroll column`` 1, ``split row`` and ``split column``, ``freeze panes`` on).
Recorded per case: the sheet's ``sheetViews`` whole.
"""

from __future__ import annotations

import datetime
import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _osascript, _quoted

SUITE = "freeze"
# case -> (base, rows, columns)
CASES: dict[str, tuple[str, int, int]] = {
    "row": ("plain", 1, 0),
    "column": ("plain", 0, 1),
    "both": ("plain", 1, 1),
    "three two": ("plain", 3, 2),
    "selected": ("selected", 1, 1),
    "refrozen": ("frozen", 3, 2),
    "unfrozen": ("frozen", 0, 0),
    "over a split": ("split", 1, 1),
}


def _book(path: Path, base: str) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    for r in range(20):
        ws.write_row(r, 0, [r * 6 + c for c in range(6)])
    if base == "selected":
        ws.set_selection("B5")
    elif base == "frozen":
        ws.freeze_panes(1, 1)
    elif base == "split":
        ws.split_panes(60, 96)
    wb.close()


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    built = {}
    for base in ("plain", "selected", "frozen", "split"):
        built[base] = folder / f"freeze_{base}.xlsx"
        _book(built[base], base)
    return {case: built[base] for case, (base, _, _) in CASES.items()}


def records(data: bytes) -> list[list[str]]:
    """The sheet's ``sheetViews`` whole."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    m = re.search(r"<sheetViews>.*?</sheetViews>", sheet, re.S)
    return [["sheet", "sheetViews", _one_line(m[0]) if m else "absent"]]


def _steps() -> dict[str, list[dict[str, object]]]:
    return {
        case: [{"op": "freeze_panes", "sheet": "Data", "rows": rows, "columns": columns}]
        for case, (_, rows, columns) in CASES.items()
    }


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (f"{SUITE}: open a workbook, freeze or unfreeze panes from the sheet scrolled to "
               "A1, and save an .xlsx copy")  # fmt: skip
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/freeze.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of each case's base (built by",
              "  capture/freeze.py), freezes or unfreezes panes (freeze_panes) and saves an",
              "  .xlsx copy"]  # fmt: skip
    return apply_job.read(SUITE, "capture/freeze.py", method, job, result, _steps(), records)


def _freeze(rows: int, columns: int) -> str:
    on = "" if rows == columns == 0 else (
        f"set split row of w to {rows}\nset split column of w to {columns}\n"
        "set freeze panes of w to true\n")  # fmt: skip
    head = ('tell application "Microsoft Excel"\nactivate object worksheet "Data" of active '
            "workbook\nset w to active window\nset freeze panes of w to false\n"
            "set scroll row of w to 1\nset scroll column of w to 1\n")  # fmt: skip
    return head + on + "end tell"


def mac() -> Path:
    """The Mac capture: ``tests/captures/freeze.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built = bases(CONTAINER / "freeze_bases")
    lines = []
    for k, (case, (_, rows, columns)) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_freeze_in{k}.xlsx", CONTAINER / f"xlio_freeze_out{k}.xlsx"
        src.write_bytes(built[case].read_bytes())
        out.unlink(missing_ok=True)
        a, b = _quoted(src.name), _quoted(out.name)
        try:
            steps = [
                'tell application "Microsoft Excel"\nset display alerts to false\n'
                f"open workbook workbook file name {_quoted(str(src))}\nend tell\ndelay 1",
                _freeze(rows, columns),
                'tell application "Microsoft Excel" to save workbook as active workbook '
                f"filename {_quoted(str(out))} file format workbook normal file format",
            ]
            why = ""
            for script in steps:
                done = _osascript(script)
                if done.returncode:
                    why = _one_line(done.stderr)
                    break
            if why or not out.exists():
                lines.append("\t".join([case, "refused", "", (why or "no copy")[:300]]))
            else:
                lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
        finally:
            _osascript('tell application "Microsoft Excel"\n'
                       f"if exists workbook {a} then close workbook {a} saving no\n"
                       f"if exists workbook {b} then close workbook {b} saving no\n"
                       "set display alerts to true\nend tell")  # fmt: skip
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    head = [
        f"# suite: {SUITE} (capture/freeze.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's base built by "
        "capture/freeze.py, panes frozen or unfrozen through AppleScript (scroll row and column "
        "1, split row and column, freeze panes), and an .xlsx copy saved",
        "\t".join(apply_job.COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
