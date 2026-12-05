"""How Excel writes a sheet's default column width, set as Format > Default Width sets it.

    uv run python -m capture.sheet_format write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.sheet_format read JOB_DIR RESULT_DIR  # .../windows/sheet_format.tsv
    uv run python -m capture.sheet_format mac                      # tests/captures/sheet_format.tsv

Each case opens a copy of a base Excel saved, sets the sheet's standard width (the default width
of columns without one of their own, in characters of the standard font) and saves it: 12.5,
10.7 and 0 on ``tests/files/excel/extent_calibri11.xlsx`` (no ``<col>``), and 12.5 on
``tests/files/excel/spans_base.xlsx`` (columns B:F with a width of their own). On Windows through
the job format's ``standard_width`` (version 1, as listed at
https://github.com/sheetmill/sheetmill/blob/ec7b5d6c5340e650e10b064d7b3a250b889bc862/docs/capture-jobs.md)
(:data:`WINDOWS_CASES`), on the Mac through AppleScript's
``standard width`` (:data:`CASES`, ``style_apply.applescript``). Recorded per case: what
``capture/layout_apply.py`` records (``sheetFormatPr``, ``cols``, rows, cells and style records).
"""

from __future__ import annotations

import datetime
import re
import subprocess
from pathlib import Path

from capture import apply_job, cli
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.fixtures import OUTPUT
from capture.layout_apply import COLUMNS, records
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "sheet_format"
PLAIN = OUTPUT / "extent_calibri11.xlsx"
SPANS = OUTPUT / "spans_base.xlsx"
WIDTHS = {"width 12.5": 12.5, "width 10.7": 10.7, "width 0": 0}


def _base_of(case: str) -> Path:
    return SPANS if case.startswith("spans") or case == "spans base" else PLAIN


def _mac(width: float) -> list[str]:
    return [f"set standard width of active sheet to {width}"]


def _win(sheet: str, width: float) -> list[dict[str, object]]:
    return [{"op": "standard_width", "sheet": sheet, "width": width}]


CASES: dict[str, list[str]] = {
    "base": [],
    **{case: _mac(width) for case, width in WIDTHS.items()},
    "spans base": [],
    "spans width 12.5": _mac(12.5),
}
"""The Mac cases, as AppleScript statements."""

WINDOWS_CASES: dict[str, list[dict[str, object]]] = {
    "base": [],
    **{case: _win("Sheet1", width) for case, width in WIDTHS.items()},
    "spans base": [],
    "spans width 12.5": _win("Data", 12.5),
}
"""The same cases through the job format."""


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("sheet_format: open a workbook Excel saved, set a sheet's default column width "
               "and save an .xlsx copy")  # fmt: skip
    return apply_job.write(job_id, out, purpose, WINDOWS_CASES,
                           {c: _base_of(c) for c in WINDOWS_CASES})  # fmt: skip


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/sheet_format.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of a base per case through the",
              "  object model, sets the sheet's standard width (standard_width) and saves an",
              "  .xlsx copy, read as capture/layout_apply.py reads its saves"]  # fmt: skip
    return apply_job.read(SUITE, "capture/sheet_format.py", method, job, result, WINDOWS_CASES,
                          records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/sheet_format.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, statements) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_format_in{k}.xlsx", CONTAINER / f"xlio_format_out{k}.xlsx"
        src.write_bytes(_base_of(case).read_bytes())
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
        f"# suite: {SUITE} (capture/sheet_format.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: the case's base opened, "
        "each case's change applied through AppleScript (style_apply.applescript) and saved; "
        "read as capture/layout_apply.py reads its saves",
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
