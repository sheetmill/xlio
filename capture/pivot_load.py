"""What Excel does on opening a pivot table whose cache asks for a refresh, or is stale.

    uv run python -m capture.pivot_load base-write JOB_ID OUT_DIR   # Excel builds the base pivot
    uv run python -m capture.pivot_load base-read JOB_DIR RESULT_DIR  # files/excel/pivot_base.xlsx

The base is built by Excel for Windows: XlsxWriter writes sheet ``Data`` (A1:C7: ``Region``,
``Item``, ``Amount``, six rows) and an empty sheet ``Pivot``; the job's ``pivot_table`` adds a
pivot table at ``Pivot!A3`` from ``Data!A1:C7`` (rows ``Region``, values the sum of ``Amount``)
as Insert > PivotTable records it, through the operation listed at
https://github.com/sheetmill/sheetmill/blob/2aa0ec859c71790129d2a35764f50f8f05d35204/docs/capture-jobs.md,
and saves an ``.xlsx`` copy, stripped as ``capture/fixtures.py`` strips Excel's copies. The job's
result is kept as ``tests/captures/windows/pivot_base.tsv`` (the step's result and the base's
SHA-256) beside its job.
"""

from __future__ import annotations

import hashlib
import json
import sys
from pathlib import Path

from capture import cli
from capture.csv_job import REQUIRES
from capture.fixtures import strip
from capture.paths import write_capture
from capture.probe import CAPTURES, control_workbook

SUITE = "pivot_load"
ROOT = Path(__file__).resolve().parent.parent
BASE = ROOT / "tests" / "files" / "excel" / "pivot_base.xlsx"
HEADER = ["Region", "Item", "Amount"]
ROWS = [
    ["East", "apples", 10],
    ["West", "pears", 20],
    ["East", "pears", 30],
    ["North", "apples", 40],
    ["West", "apples", 50],
    ["East", "plums", 60],
]
PIVOT = {
    "op": "pivot_table", "source": "Data!A1:C7", "destination": "Pivot!A3",
    "name": "PivotTable1", "rows": ["Region"], "values": [{"field": "Amount", "function": "sum"}],
}  # fmt: skip


def _data(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    data = wb.add_worksheet("Data")
    data.write_row(0, 0, HEADER)
    for r, row in enumerate(ROWS, 1):
        data.write_row(r, 0, row)
    wb.add_worksheet("Pivot")
    wb.close()


def base_write(job_id: str, out: Path) -> Path:
    """The Windows job that builds the base: ``job.json`` and ``files/``."""
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    _data(folder / "files" / "data.xlsx")
    (folder / "files" / "control.xlsx").write_bytes(control_workbook(lambda wb: None))
    manifest = {
        "schema": 1, "job_id": job_id, "package": "xlio",
        "purpose": f"{SUITE}: build a pivot table from a range, as Insert > PivotTable records it, "
                   "and save an .xlsx copy (the base of the suite's cases)",
        "requires": REQUIRES, "limits": {"job_seconds": 600, "step_seconds": 120},
        "on_refused_open": "record", "control": "control.xlsx", "audit": False,
        "workbooks": [{"file": "data.xlsx", "steps": [
            {"op": "open"}, PIVOT, {"op": "save_as", "name": "pivot_base.xlsx", "format": "xlsx"},
        ]}],
    }  # fmt: skip
    (folder / "job.json").write_text(json.dumps(manifest, indent=2) + "\n")
    return folder


def base_read(job: Path, result: Path) -> Path:
    """``tests/files/excel/pivot_base.xlsx``, stripped, and ``windows/pivot_base.tsv``."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    manifest = (job / "job.json").read_bytes()
    if header["manifest_sha256"] != hashlib.sha256(manifest).hexdigest():
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    BASE.write_bytes(strip((result / "artifacts" / "pivot_base.xlsx").read_bytes()))
    steps = outcome["workbooks"][0]["steps"]
    built = steps[1]  # open, pivot_table, save_as
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    lines = [
        "# suite: pivot_base",
        "# generator: capture/pivot_load.py",
        "# method: the job beside this file builds a pivot table with the job format's pivot_table",
        "#   and saves an .xlsx copy, kept stripped as tests/files/excel/pivot_base.xlsx",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        "kind\tvalue",
        "pivot_table\t" + json.dumps(built.get("result"), sort_keys=True),
        "base_sha256\t" + hashlib.sha256(BASE.read_bytes()).hexdigest(),
    ]
    windows = CAPTURES / "windows"
    write_capture(windows / "pivot_base.tsv", lines)
    (windows / "pivot_base.job.json").write_bytes(manifest)
    return BASE


if __name__ == "__main__":
    cli.main(__doc__, {
        "base-write": (base_write, ["job_id", "out:path"], "write the base's Windows job folder"),
        "base-read": (base_read, ["job:path", "result:path"], "keep the base from its result"),
    })  # fmt: skip
