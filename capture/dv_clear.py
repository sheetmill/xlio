"""What Excel writes when Data Validation's Clear All takes a range out of the sheet's rules.

    uv run python -m capture.dv_clear mac                      # captures/dv_clear.tsv
    uv run python -m capture.dv_clear write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.dv_clear read JOB_DIR RESULT_DIR  # windows/dv_clear.tsv

The base (XlsxWriter's, sheets ``Data`` and ``Lists``): a list rule on A1:A10, a whole-number rule
on B1:C5 and D8, and, written into the sheet's extension as Excel writes a rule whose list is on
another sheet, a list rule on E1:E5 (``Lists!$A$1:$A$2``). Each case selects a range and clears
it as a person does: Data > Data Validation, Clear All, OK (Windows: key tips Alt, A, V, V, the
"more than one type of validation" question answered with Enter where the range holds two rules,
Alt+C, Tab to OK, Enter, by the job format's ``press_keys``, version 1 as listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md;
the Mac: Data > Validation..., the question answered, Clear All, OK, by System Events in
``dv_clear.applescript``). Recorded per case: the sheet's ``dataValidations`` whole and its
``extLst`` whole.
"""

from __future__ import annotations

import datetime
import io
import re
import subprocess
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "dv_clear"
COLUMNS = ["case", "kind", "index", "xml"]
X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
XM = "http://schemas.microsoft.com/office/excel/2006/main"
# case -> (range, the range holds more than one rule)
CASES: dict[str, tuple[str, bool]] = {
    "inside a rule": ("A3:A5", False),
    "a rule's first cells": ("A1:A2", False),
    "across two rules": ("A1:C2", True),
    "a rule's whole first area": ("B1:C5", False),
    "a cell of the extension's rule": ("E2", False),
    "a whole rule": ("A1:A10", False),
}


def base(path: Path) -> None:
    """The base: three rules, one in the sheet's extension."""
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    ws.data_validation("A1:A10", {"validate": "list", "source": ["Open", "Closed"]})
    ws.data_validation("B1:C5", {"validate": "integer", "criteria": "between", "minimum": 1,
                                 "maximum": 9, "multi_range": "B1:C5 D8"})  # fmt: skip
    lists = wb.add_worksheet("Lists")
    lists.write_column(0, 0, ["a", "b"])
    wb.close()
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    sheet = parts["xl/worksheets/sheet1.xml"].decode()
    ext = (
        f'<extLst><ext uri="{{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}}" xmlns:x14="{X14}">'
        f'<x14:dataValidations count="1" xmlns:xm="{XM}"><x14:dataValidation type="list" '
        'allowBlank="1" showInputMessage="1" showErrorMessage="1"><x14:formula1>'
        "<xm:f>Lists!$A$1:$A$2</xm:f></x14:formula1><xm:sqref>E1:E5</xm:sqref>"
        "</x14:dataValidation></x14:dataValidations></ext></extLst>"
    )
    sheet = sheet.replace("</worksheet>", ext + "</worksheet>")
    parts["xl/worksheets/sheet1.xml"] = sheet.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def records(data: bytes) -> list[list[str]]:
    """The sheet's ``dataValidations`` and ``extLst``, each whole."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    out = []
    for name in ("dataValidations", "extLst"):
        m = re.search(rf"<{name}\b.*?</{name}>|<{name}\b[^>]*/>", sheet, re.S)
        out.append(["sheet", name, _one_line(m[0]) if m else "absent"])
    return out


def _step(case: str) -> dict[str, object]:
    ref, two = CASES[case]
    keys: list[object] = [{"key": "alt"}, {"wait": 1}, "a", {"wait": 1}, "v", {"wait": 1}, "v",
                          {"wait": 3}]  # fmt: skip
    if two:
        keys += [{"key": "enter"}, {"wait": 3}]
    # Clear All keeps the focus: Tab moves it to OK
    keys += [{"chord": ["alt", "c"]}, {"wait": 1}, {"key": "tab"}, {"wait": 0.5},
             {"key": "enter"}, {"wait": 2}]  # fmt: skip
    return {"op": "press_keys", "sheet": "Data", "select": f"Data!{ref}", "keys": keys}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("dv_clear: open a workbook with validation rules, clear a range by Data "
               "Validation's Clear All (keystrokes) and save an .xlsx copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    built = out / "dv_clear_base.xlsx"
    base(built)
    return apply_job.write(job_id, out, purpose, {c: [_step(c)] for c in CASES}, built)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/dv_clear.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of a base (built by",
              "  capture/dv_clear.py) per case, clears a range by Data Validation's Clear All",
              "  (keystrokes) and saves an .xlsx copy"]  # fmt: skip
    return apply_job.read(SUITE, "capture/dv_clear.py", method, job, result,
                          {c: [_step(c)] for c in CASES}, records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/dv_clear.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, (ref, _)) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_dvc_in{k}.xlsx", CONTAINER / f"xlio_dvc_out{k}.xlsx"
        base(src)
        out.unlink(missing_ok=True)
        try:
            run = subprocess.run(
                ["osascript", str(HERE / "dv_clear.applescript"), str(src), str(out), ref],
                capture_output=True, text=True, check=False, timeout=int(TIME_LIMIT),
            )  # fmt: skip
            if run.returncode != 0 or not out.exists():
                said = re.search(r"error: (.*)", run.stderr)
                error = _one_line(said[1] if said else run.stderr)
                print(case, "refused:", error, flush=True)
                lines.append("\t".join([case, "refused", "", error[:300]]))
            else:
                lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
        finally:
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    head = [
        f"# suite: {SUITE} (capture/dv_clear.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's base built by "
        "capture/dv_clear.py, a range cleared by Data > Validation, Clear All, by System Events "
        "(dv_clear.applescript), and the workbook saved",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
