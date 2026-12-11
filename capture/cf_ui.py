"""Where a conditional format Excel's New Rule dialog adds goes, beside the sheet's.

    uv run python -m capture.cf_ui write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.cf_ui read JOB_DIR RESULT_DIR  # .../windows/cf_ui.tsv
    uv run python -m capture.cf_ui mac                      # tests/captures/cf_ui.tsv

A person's route on Windows, by the job format's ``press_keys`` (version 1, as listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md):
a range selected, the Home tab's key tips (Alt, H, L, N: Conditional Formatting > New Rule), and
Enter to accept the dialog's first rule as it opens (a two-color scale), then the copy saved. On
the Mac, the same by System Events (``cf_ui.applescript``): Format > Conditional Formatting...,
the Manage Rules dialog's +, the New Formatting Rule dialog's OK as it opens, Manage Rules' OK.
The base XlsxWriter builds holds a cell-value rule on A1:A6 (priority 1). Cases: one rule on
B1:B6; two in turn, on B1:B6 then C1:C6; one on A1:A6, the range that has a rule. Recorded per
case: what ``capture/add_parts.py`` records (the sheet's conditional formats, its extension, the
differential formats).
"""

from __future__ import annotations

import datetime
import re
import subprocess
from pathlib import Path

from capture import add_parts, apply_job, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "cf_ui"
NEW_RULE: list[object] = [{"key": "alt"}, {"wait": 1}, "h", {"wait": 1}, "l", {"wait": 1}, "n",
                          {"wait": 2}, {"key": "enter"}, {"wait": 1}]  # fmt: skip


def _new_rule(cells: str) -> dict[str, object]:
    return {"op": "press_keys", "sheet": "Data", "select": f"Data!{cells}", "keys": NEW_RULE}


CASES: dict[str, list[dict[str, object]]] = {
    "one beside": [_new_rule("B1:B6")],
    "two beside": [_new_rule("B1:B6"), _new_rule("C1:C6")],
    "same range": [_new_rule("A1:A6")],
}


def _base(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    for r in range(6):
        ws.write_row(r, 0, [r * 3 + c for c in range(3)])
    red = wb.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006"})
    ws.conditional_format("A1:A6", {"type": "cell", "criteria": ">", "value": 5, "format": red})
    wb.close()


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("cf_ui: open a workbook with a conditional format, add one or two more through "
               "the New Rule dialog by keystrokes and save an .xlsx copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    base = out / "cf_ui_base.xlsx"
    _base(base)
    return apply_job.write(job_id, out, purpose, CASES, base)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/cf_ui.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of the base (built by",
              "  capture/cf_ui.py) per case, adds rules through the New Rule dialog by",
              "  keystrokes and saves an .xlsx copy"]  # fmt: skip
    return apply_job.read(SUITE, "capture/cf_ui.py", method, job, result, CASES, add_parts.records)


MAC_CASES = {"one beside": ["B1:B6"], "two beside": ["B1:B6", "C1:C6"], "same range": ["A1:A6"]}


def mac() -> Path:
    """The Mac capture: ``tests/captures/cf_ui.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, ranges) in enumerate(MAC_CASES.items()):
        src, out = CONTAINER / f"xlio_cf_in{k}.xlsx", CONTAINER / f"xlio_cf_out{k}.xlsx"
        _base(src)
        out.unlink(missing_ok=True)
        try:
            run = subprocess.run(
                ["osascript", str(HERE / "cf_ui.applescript"), str(src), str(out), *ranges],
                capture_output=True, text=True, check=False, timeout=int(TIME_LIMIT),
            )  # fmt: skip
            if run.returncode != 0 or not out.exists():
                said = re.search(r"error: (.*)", run.stderr)
                error = _one_line(said[1] if said else run.stderr)[:200]
                lines.append("\t".join([case, "refused", "", error]))
            else:
                lines += ["\t".join([case, *r]) for r in add_parts.records(out.read_bytes())]
        finally:
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    head = [
        f"# suite: {SUITE} (capture/cf_ui.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: the base built by capture/cf_ui.py, rules "
        "added through the Manage Rules and New Formatting Rule dialogs by System Events "
        "(cf_ui.applescript), and the workbook saved",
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
