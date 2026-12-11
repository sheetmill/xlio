"""How Excel writes row and column formats, widths, heights and merges it applies, then saves.

    uv run python -m capture.layout_apply mac                    # tests/captures/layout_apply.tsv
    uv run python -m capture.layout_apply write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.layout_apply read JOB_DIR RESULT_DIR  # .../windows/layout_apply.tsv
    uv run python -m capture.layout_apply ops-write JOB_ID OUT_DIR      # the second job's folder
    uv run python -m capture.layout_apply ops-read JOB_DIR RESULT_DIR   # .../windows/layout_ops.tsv

Each case (:data:`CASES`) opens a copy of ``tests/files/excel/style_base.xlsx`` (Excel saved it:
A1:A3 formatted, B2:C4 numbers), applies a change through AppleScript (``style_apply.applescript``),
and saves it: a bold column or row, with cells or without; a column width in characters; a hidden
column or row, and a width or height of 0; a row height; a larger font left for Excel to fit its
row; a merge, and a merge undone. Recorded per case: the sheet's ``sheetFormatPr`` and ``cols``
elements, every row's start tag, every cell of A1:E6 as written, the ``mergeCells`` element, and
``styles.xml``'s records and counts as in ``style_apply``.

The Windows jobs use sheetmill's job format, version 1. The first (at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md)
runs the cases its ``set_size`` operation can make (:data:`WINDOWS_CASES`: widths and heights, 0
included) on the same workbook and saves each, recording the same columns, plus the width or height
Excel reports once it is set (kind ``set_size``). The second (``ops-write``, ``ops-read``; at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md)
formats whole columns and rows, hides them, and merges and unmerges cells (:data:`OPS_CASES`).
"""

from __future__ import annotations

import datetime
import hashlib
import io
import json
import re
import subprocess
import sys
import zipfile
from pathlib import Path

from capture import apply_job, cli, edges_probe
from capture.csv_job import REQUIRES
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, control_workbook, excel_version
from capture.style_apply import BASE
from capture.style_apply import records as style_records

SUITE = "layout_apply"
COLUMNS = ["case", "kind", "index", "xml"]
REFS = [f"{c}{r}" for r in range(1, 7) for c in "ABCDE"]


def _set(target: str, what: str) -> str:
    where = 'range "' + target + '" of active sheet'
    return "set " + what.replace("X", where)


CASES: dict[str, list[str]] = {
    "base": [],
    "col style": [_set("B:B", "bold of font object of X to true")],
    "col style empty": [_set("E:E", "bold of font object of X to true")],
    "row style": [_set("3:3", "bold of font object of X to true")],
    "row style empty": [_set("6:6", "bold of font object of X to true")],
    "col width": [_set("B:B", "column width of X to 20")],
    "col width two": [_set("D:E", "column width of X to 15")],
    "col hidden": ['set hidden of entire column of range "C1" of active sheet to true'],
    "col width zero": [_set("C:C", "column width of X to 0")],
    "row height": [_set("3:3", "row height of X to 30")],
    "row hidden": ['set hidden of entire row of range "A4" of active sheet to true'],
    "row height zero": [_set("4:4", "row height of X to 0")],
    "row fit": [_set("B3", "font size of font object of X to 24")],
    "merge": ['merge range "B2:C3" of active sheet'],
    "merge unmerge": ['merge range "B2:C3" of active sheet',
                      'unmerge range "B2:C3" of active sheet'],
}  # fmt: skip


WINDOWS = CAPTURES / "windows"
CONTROL = "control.xlsx"
# The cases the job format can make: case -> the set_size step (None: open and save only).
WINDOWS_CASES: dict[str, dict[str, object] | None] = {
    "base": None,
    "col width": {"columns": "B:B", "width": 20},
    "col width two": {"columns": "D:E", "width": 15},
    "col width zero": {"columns": "C:C", "width": 0},
    "row height": {"rows": "3:3", "height": 30},
    "row height zero": {"rows": "4:4", "height": 0},
}


def records(data: bytes) -> list[list[str]]:
    """(kind, index, xml) of a saved workbook's sheet layout, cells and style records."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    out = []
    for name in ("sheetFormatPr", "cols", "mergeCells"):
        m = re.search(rf"<{name}\b[^>]*?/>|<{name}\b.*?</{name}>", sheet, re.S)
        out.append([name, "", m[0] if m else "absent"])
    for m in re.finditer(r'<row r="(\d+)"[^>]*>', sheet):
        out.append(["row", m[1], m[0]])
    for ref in REFS:
        m = re.search(rf'<c r="{ref}"[^>]*?/>|<c r="{ref}"[^>]*?>.*?</c>', sheet, re.S)
        out.append(["cell", ref, m[0] if m else "absent"])
    out += [r for r in style_records(data) if r[0] != "cell"]
    return out


def mac() -> Path:
    """The Mac capture: ``tests/captures/layout_apply.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, statements) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_layout_in{k}.xlsx", CONTAINER / f"xlio_layout_out{k}.xlsx"
        src.write_bytes(BASE.read_bytes())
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
    head = [
        f"# suite: {SUITE} (capture/layout_apply.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: tests/files/excel/style_base.xlsx opened, "
        "each case's change applied through AppleScript (style_apply.applescript) and saved; "
        "the saved sheet's layout elements, rows, cells and styles.xml records",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


OPS_CASES: dict[str, list[dict[str, object]]] = {
    "base": [],
    "col style": [{"op": "format", "range": "B:B", "font": {"bold": True}}],
    "col style empty": [{"op": "format", "range": "E:E", "font": {"bold": True}}],
    "row style": [{"op": "format", "range": "3:3", "font": {"bold": True}}],
    "row style empty": [{"op": "format", "range": "6:6", "font": {"bold": True}}],
    "col hidden": [{"op": "hide", "columns": "C:C", "hidden": True}],
    "row hidden": [{"op": "hide", "rows": "4:4", "hidden": True}],
    "merge": [{"op": "merge", "range": "B2:C3"}],
    "merge unmerge": [{"op": "merge", "range": "B2:C3"}, {"op": "unmerge", "range": "B2:C3"}],
}
"""The second Windows job: formats of whole columns and rows, hiding and merges."""


def ops_write(job_id: str, out: Path) -> Path:
    """The second Windows job's folder."""
    purpose = ("layout_ops: open a workbook Excel saved, format whole columns or rows, hide a "
               "column or row, merge and unmerge, and save an .xlsx copy")  # fmt: skip
    return apply_job.write(job_id, out, purpose, OPS_CASES, BASE)


def ops_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/layout_ops.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of tests/files/excel/style_base.xlsx",
              "  per case through the object model, formats whole columns or rows (format),",
              "  hides (hide) or merges (merge, unmerge) and saves an .xlsx copy, read as the Mac",
              "  capture layout_apply is read"]  # fmt: skip
    return apply_job.read("layout_ops", "capture/layout_apply.py", method, job, result,
                          OPS_CASES, records)  # fmt: skip


def _name(k: int) -> str:
    return f"case{k:02d}.xlsx"


def _saved(k: int) -> str:
    return f"case{k:02d}.saved.xlsx"


def manifest(job_id: str) -> dict[str, object]:
    """The Windows job: each case's workbook opened, its size set, and saved as ``.xlsx``."""
    workbooks = []
    for k, size in enumerate(WINDOWS_CASES.values()):
        steps: list[dict[str, object]] = [{"op": "open"}]
        if size is not None:
            steps.append({"op": "set_size", **size})
        steps.append({"op": "save_as", "name": _saved(k), "format": "xlsx"})
        workbooks.append({"file": _name(k), "steps": steps})
    return {
        "schema": 1,
        "job_id": job_id,
        "package": "xlio",
        "purpose": "layout_apply: open a workbook Excel saved, set a column width or a row "
        "height (0 included) and save an .xlsx copy, to read the widths and heights written",
        "requires": REQUIRES,
        "limits": {"job_seconds": 1800, "step_seconds": 300},
        "on_refused_open": "record",
        "control": CONTROL,
        "audit": False,
        "workbooks": workbooks,
    }


def write(job_id: str, out: Path) -> Path:
    """The Windows job's folder: ``job.json`` and ``files/``."""
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    (folder / "job.json").write_text(json.dumps(manifest(job_id), indent=2) + "\n")
    (folder / "files" / CONTROL).write_bytes(control_workbook(edges_probe.fill))
    for k in range(len(WINDOWS_CASES)):
        (folder / "files" / _name(k)).write_bytes(BASE.read_bytes())
    return folder


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/layout_apply.tsv`` and its manifest, from a job and its result."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    if header["manifest_sha256"] != _sha256(job / "job.json"):
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    for name, entry in header["inputs"].items():
        if entry["sha256"] != _sha256(job / "files" / name):
            sys.exit(f"the result's input {name} is not this job's")
    lines = []
    cases = zip(WINDOWS_CASES.items(), outcome["workbooks"], strict=True)
    for k, ((case, size), wb) in enumerate(cases):
        failed = next((st for st in wb["steps"] if st["status"] != "ok"), None)
        if failed is not None:
            error = str(failed.get("result") or failed["status"])[:200]
            lines.append("\t".join([case, "refused", "", error]))
            continue
        if size is not None:
            reported = json.dumps(wb["steps"][1]["result"], sort_keys=True)
            lines.append("\t".join([case, "set_size", "", reported]))
        data = (result / "artifacts" / _saved(k)).read_bytes()
        lines += ["\t".join([case, *r]) for r in records(data)]
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    head = [
        f"# suite: {SUITE}",
        "# generator: capture/layout_apply.py",
        f"# method: the job beside this file ({SUITE}.job.json) opens a copy of",
        "#   tests/files/excel/style_base.xlsx per case through the object model, sets a column",
        "#   width or row height (set_size) and saves an .xlsx copy, read as the Mac capture is",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        "\t".join(COLUMNS),
    ]
    WINDOWS.mkdir(exist_ok=True)
    out = WINDOWS / f"{SUITE}.tsv"
    write_capture(out, head + lines)
    (WINDOWS / f"{SUITE}.job.json").write_bytes((job / "job.json").read_bytes())
    return out


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "write": (write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (read, ["job:path", "result:path"], "read the Windows job's result"),
        "ops-write": (ops_write, ["job_id", "out:path"], "write the second Windows job's folder"),
        "ops-read": (ops_read, ["job:path", "result:path"], "read the second Windows job's result"),
    })  # fmt: skip
