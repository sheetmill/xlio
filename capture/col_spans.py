"""How Excel splits and joins a sheet's ``<col>`` spans, fits a column, and adds rows by format.

    uv run python -m capture.col_spans bases JOB_ID OUT_DIR      # the base's job, for Windows
    uv run python -m capture.col_spans keep JOB_DIR RESULT_DIR   # files/excel/spans_base.xlsx
    uv run python -m capture.col_spans write JOB_ID OUT_DIR      # the cases' job, for Windows
    uv run python -m capture.col_spans read JOB_DIR RESULT_DIR   # .../windows/col_spans.tsv
    uv run python -m capture.col_spans mac                       # tests/captures/col_spans.tsv

A base with one ``<col>`` over B:F (width 20, set by XlsxWriter) and numbers and a long text in
A1:C3 is saved once by Excel for Windows (the ``bases`` job); ``keep`` stores that save as
``tests/files/excel/spans_base.xlsx``. The cases change one column inside the span (its width,
hiding, a bold format), change it and set it back, give the next column the span's width, fit a
column to its contents, enlarge the font of a cell in a row the sheet lacks (with a value and
without), and hide such a row: through the job format (version 1, as listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md;
:data:`WINDOWS_CASES`) on Windows, through
AppleScript (``style_apply.applescript``, :data:`CASES`) on the Mac. Recorded per case: what
``capture/layout_apply.py`` records (the sheet's ``sheetFormatPr``, ``cols``, rows, the cells of
A1:E6, ``mergeCells`` and the style records).
"""

from __future__ import annotations

import datetime
import re
import subprocess
from pathlib import Path

from capture import apply_job, cli
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.fixtures import OUTPUT, strip
from capture.layout_apply import COLUMNS, records
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "col_spans"
BASE = OUTPUT / "spans_base.xlsx"


def build(path: Path) -> None:
    """The base: columns B:F 20 wide, one ``<col>``; numbers in A1:B3 and a long text in C2."""
    import xlsxwriter

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    ws.set_column(1, 5, 20)
    for r in range(3):
        ws.write_number(r, 0, r + 1)
        ws.write_number(r, 1, (r + 1) * 10)
    ws.write_string(1, 2, "a text longer than the column is wide, to fit it to")
    wb.close()


def _on(target: str, what: str) -> str:
    return "set " + what.replace("X", f'range "{target}" of active sheet')


CASES: dict[str, list[str]] = {
    "base": [],
    "split width": [_on("D:D", "column width of X to 30")],
    "split hidden": ['set hidden of entire column of range "D1" of active sheet to true'],
    "split style": [_on("D:D", "bold of font object of X to true")],
    "set back": [_on("D:D", "column width of X to 30"), _on("D:D", "column width of X to 20")],
    "neighbor": [_on("G:G", "column width of X to 20")],
    "fit": ['autofit entire column of range "C1" of active sheet'],
    "row font": [_on("A10", "font size of font object of X to 24")],
    "row font value": [_on("A11", 'value of X to "x"'),
                       _on("A11", "font size of font object of X to 24")],
    "row hidden": ['set hidden of entire row of range "A14" of active sheet to true'],
}  # fmt: skip
"""The Mac cases, as AppleScript statements."""

WINDOWS_CASES: dict[str, list[dict[str, object]]] = {
    "base": [],
    "split width": [{"op": "set_size", "columns": "D:D", "width": 30}],
    "split hidden": [{"op": "hide", "columns": "D:D", "hidden": True}],
    "split style": [{"op": "format", "range": "D:D", "font": {"bold": True}}],
    "set back": [{"op": "set_size", "columns": "D:D", "width": 30},
                 {"op": "set_size", "columns": "D:D", "width": 20}],
    "neighbor": [{"op": "set_size", "columns": "G:G", "width": 20}],
    "fit": [{"op": "autofit", "columns": "C:C"}],
    "row font": [{"op": "format", "range": "A10", "font": {"size": 24}}],
    "row font value": [{"op": "write", "range": "A11", "values": [["x"]]},
                       {"op": "format", "range": "A11", "font": {"size": 24}}],
    "row hidden": [{"op": "hide", "rows": "14:14", "hidden": True}],
}  # fmt: skip
"""The same cases through the job format."""


def bases_write(job_id: str, out: Path) -> Path:
    """The base's job: the base built, opened and saved as ``.xlsx``."""
    built = out / f"{job_id}-built.xlsx"
    built.parent.mkdir(parents=True, exist_ok=True)
    build(built)
    purpose = "col_spans: open a workbook with one span of columns and save an .xlsx copy"
    return apply_job.write(job_id, out, purpose, {"base": []}, built)


def keep(job: Path, result: Path) -> Path:
    """The base's save, stripped, as ``tests/files/excel/spans_base.xlsx``."""
    del job
    BASE.write_bytes(strip((result / "artifacts" / "case00.saved.xlsx").read_bytes()))
    return BASE


def windows_write(job_id: str, out: Path) -> Path:
    """The cases' job."""
    purpose = ("col_spans: open a workbook Excel saved, change, fit or hide columns, format or "
               "hide rows it lacks, and save an .xlsx copy")  # fmt: skip
    return apply_job.write(job_id, out, purpose, WINDOWS_CASES, BASE)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/col_spans.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of tests/files/excel/spans_base.xlsx",
              "  per case through the object model, sets widths (set_size), hides (hide), fits",
              "  (autofit), writes or formats (write, format), and saves an .xlsx copy, read as",
              "  capture/layout_apply.py reads its saves"]  # fmt: skip
    return apply_job.read(SUITE, "capture/col_spans.py", method, job, result, WINDOWS_CASES,
                          records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/col_spans.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, statements) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_spans_in{k}.xlsx", CONTAINER / f"xlio_spans_out{k}.xlsx"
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
        f"# suite: {SUITE} (capture/col_spans.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: tests/files/excel/spans_base.xlsx opened, "
        "each case's change applied through AppleScript (style_apply.applescript) and saved; "
        "read as capture/layout_apply.py reads its saves",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "bases": (bases_write, ["job_id", "out:path"], "write the base's job folder"),
        "keep": (keep, ["job:path", "result:path"], "keep the base Excel saved"),
        "write": (windows_write, ["job_id", "out:path"], "write the cases' job folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the cases' job result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
