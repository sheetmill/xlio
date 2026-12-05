"""How Excel cuts a conditional format's ranges when Clear Formats takes part of them away.

    uv run python -m capture.clear_cuts write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.clear_cuts read JOB_DIR RESULT_DIR  # .../windows/clear_cuts.tsv
    uv run python -m capture.clear_cuts mac                      # tests/captures/clear_cuts.tsv

Each case's base, built by XlsxWriter, holds one sheet ``Data`` with numbers in A1:H8 and one
conditional format (a cell-value rule, a data bar with its Excel 2010 half or without one, or a
color scale) over the case's range, which may have several areas; the case clears one range's
formats, or two in turn (:data:`CUTS`): on Windows through the job format's (version 1, as
listed at
https://github.com/sheetmill/sheetmill/blob/ec7b5d6c5340e650e10b064d7b3a250b889bc862/docs/capture-jobs.md)
``clear``
(``what``: ``formats``), on the Mac through AppleScript's ``clear range formats``. Recorded per
case: the ``sqref`` of every ``conditionalFormatting`` and every ``xm:sqref`` of the extension
list, in order.
"""

from __future__ import annotations

import datetime
import io
import re
import subprocess
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "clear_cuts"
COLUMNS = ["case", "kind", "index", "xml"]

# case -> (kind, the rule's range, the ranges cleared in turn)
CUTS: dict[str, tuple[str, str, list[str]]] = {
    "cell column middle": ("cell", "E1:E5", ["E2"]),
    "bar column middle": ("bar", "E1:E5", ["E2"]),
    "cell column wide": ("cell", "E1:E5", ["D2:F2"]),
    "bar column wide": ("bar", "E1:E5", ["D2:F2"]),
    "cell column low": ("cell", "E1:E5", ["E4"]),
    "cell row middle": ("cell", "A1:E1", ["C1"]),
    "cell row tall": ("cell", "A1:E1", ["C1:C3"]),
    "cell block middle": ("cell", "A1:C3", ["B2"]),
    "bar block middle": ("bar", "A1:C3", ["B2"]),
    "cell block corner br": ("cell", "A1:C3", ["C3"]),
    "cell block corner bl": ("cell", "A1:C3", ["A3"]),
    "cell block corner tr": ("cell", "A1:C3", ["C1"]),
    "cell block two rows": ("cell", "A1:C5", ["B2:B3"]),
    "cell block left edge": ("cell", "A1:C3", ["A2"]),
    "cell block across": ("cell", "A1:C3", ["A2:D2"]),
    "cell block down": ("cell", "A1:C3", ["B1:B4"]),
    "cell big middle": ("cell", "A1:E5", ["B2:D4"]),
    "cell two areas": ("cell", "A1:A3 C1:C3", ["A2:C2"]),
    "cell two areas first": ("cell", "A1:A3 C1:C3", ["A2"]),
    "cell three areas": ("cell", "A1:A3 C1:C3 E1:E3", ["A2:E2"]),
    "cell twice": ("cell", "A1:C3", ["B2", "A1"]),
    "cell twice apart": ("cell", "A1:E5", ["B2", "D4"]),
    "cell areas stacked": ("cell", "A1:C1 A3:C3", ["B1:B3"]),
    "bar row middle": ("bar", "A1:E1", ["B1"]),
    "bar block left": ("bar", "A1:C5", ["A2"]),
    "bar column low": ("bar", "E1:E5", ["E4"]),
    "bar two areas": ("bar", "A1:A3 C1:C5", ["A2:C2"]),
    "bar 2007 column middle": ("bar2007", "E1:E5", ["E2"]),
    "scale column middle": ("scale", "E1:E5", ["E2"]),
    "cell row left": ("cell", "A1:E1", ["B1"]),
}


def build(path: Path, kind: str, ranges: str) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    for r in range(8):
        ws.write_row(r, 0, [r * 8 + c for c in range(8)])
    first = ranges.split()[0]
    if kind == "bar":
        rule: dict[str, object] = {"type": "data_bar", "data_bar_2010": True}
    elif kind == "bar2007":
        rule = {"type": "data_bar", "data_bar_2010": False}
    elif kind == "scale":
        rule = {"type": "2_color_scale"}
    else:
        rule = {"type": "cell", "criteria": ">", "value": 5,
                "format": wb.add_format({"bg_color": "#FFC7CE"})}  # fmt: skip
    if " " in ranges:
        rule["multi_range"] = ranges
    ws.conditional_format(first, rule)
    wb.close()


def records(data: bytes) -> list[list[str]]:
    """(kind, index, sqref) of every conditional format's ranges, base and extension."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    base = re.findall(r'<conditionalFormatting\b[^>]*?sqref="([^"]*)"', sheet)
    x14 = re.findall(r"<xm:sqref>([^<]*)</xm:sqref>", sheet)
    out = [["sqref", str(k), s] for k, s in enumerate(base)]
    out += [["x14", str(k), s] for k, s in enumerate(x14)]
    return out or [["sqref", "", "absent"]]


WINDOWS_CASES: dict[str, list[dict[str, object]]] = {
    case: [{"op": "clear", "range": f"Data!{r}", "what": "formats"} for r in cleared]
    for case, (_, _, cleared) in CUTS.items()
}
CASES: dict[str, list[str]] = {
    case: [f'clear range formats range "{r}" of active sheet' for r in cleared]
    for case, (_, _, cleared) in CUTS.items()
}


def bases(folder: Path) -> dict[str, Path]:
    out = {}
    for k, (case, (kind, ranges, _)) in enumerate(CUTS.items()):
        out[case] = folder / f"clear_cuts_{k:02d}.xlsx"
        build(out[case], kind, ranges)
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("clear_cuts: open a workbook with one conditional format, clear the formats of "
               "part of its ranges and save an .xlsx copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    return apply_job.write(job_id, out, purpose, WINDOWS_CASES, bases(out))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/clear_cuts.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of each case's base (built by",
              "  capture/clear_cuts.py), clears the formats of the case's ranges in turn and",
              "  saves an .xlsx copy"]  # fmt: skip
    return apply_job.read(SUITE, "capture/clear_cuts.py", method, job, result, WINDOWS_CASES,
                          records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/clear_cuts.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built = bases(CONTAINER)
    lines = []
    try:
        for k, (case, statements) in enumerate(CASES.items()):
            src, out = CONTAINER / f"xlio_cuts_in{k}.xlsx", CONTAINER / f"xlio_cuts_out{k}.xlsx"
            src.write_bytes(built[case].read_bytes())
            out.unlink(missing_ok=True)
            try:
                run = subprocess.run(
                    ["osascript", str(HERE / "style_apply.applescript"), str(src), str(out),
                     *statements],
                    capture_output=True, text=True, check=False, timeout=int(TIME_LIMIT),
                )  # fmt: skip
                if run.returncode != 0 or not out.exists():
                    said = re.search(r"error: (.*)", run.stderr)
                    lines.append("\t".join([case, "refused", "", (said[1] if said else "")[:200]]))
                else:
                    lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
            finally:
                src.unlink(missing_ok=True)
                out.unlink(missing_ok=True)
            print(case, flush=True)
    finally:
        for path in built.values():
            path.unlink(missing_ok=True)
    head = [
        f"# suite: {SUITE} (capture/clear_cuts.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's base built by "
        "capture/clear_cuts.py, the case's ranges' formats cleared in turn through AppleScript "
        "(style_apply.applescript) and the workbook saved",
        "\t".join(COLUMNS),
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
