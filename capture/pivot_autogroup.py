"""What Excel writes when it groups dates on its own: a date field ticked in the field list.

    uv run python -m capture.pivot_autogroup write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_autogroup read JOB_DIR RESULT_DIR  # windows/pivot_autogroup.tsv

Windows only, with a person at the machine: Excel groups a date field by itself only when a
person adds it from the PivotTable Fields pane (neither the object model nor AppleScript does).
The base is ``capture/pivot_group.py``'s data without a pivot table. The job builds ``PT`` at
``Pivot!A3`` with the sum of Amount only (``pivot_table``), then waits for the person
(``person``), who ticks the field Date in the field list; then it saves the grouped copy (kept
stripped as ``tests/files/pivot_group/auto.grouped.xlsx``), copies ``Next`` over ``Data``
(``copy_range``), refreshes ``PT`` (``refresh_pivot``) and saves an ``.xlsx`` copy, operations
listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md.
Recorded: the refreshed copy's pivot parts and sheet ``Pivot``'s cells, as
``capture/pivot_refresh.py`` records them.
"""

from __future__ import annotations

import datetime
from pathlib import Path

from capture import apply_job, cli, pivot_group, pivot_refresh
from capture.fixtures import strip
from capture.pivot_load import anonymous

SUITE = "pivot_autogroup"
REF = pivot_group.REF
MESSAGE = (
    "Click cell A3 on sheet Pivot so that the PivotTable Fields pane shows. In the pane's list "
    "of fields, tick the checkbox of the field Date, and nothing else. Then say done."
)
EXPECT = (
    "Excel adds Date to Rows; it may add Years and Quarters (or Months) of its own and show "
    "years under Row Labels. Note whether it did, and whether File > Options > Data > 'Disable "
    "automatic grouping of Date/Time columns in PivotTables' is ticked."
)


def _book(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    date = wb.add_format({"num_format": "yyyy-mm-dd"})
    for name, rows in (("Data", pivot_group.DATA), ("Next", pivot_group.NEXT)):
        ws = wb.add_worksheet(name)
        for r, row in enumerate(rows):
            for c, value in enumerate(row):
                if isinstance(value, datetime.datetime):
                    ws.write_datetime(r, c, value, date)
                else:
                    ws.write(r, c, value)
    wb.add_worksheet("Pivot")
    wb.close()


def _steps() -> dict[str, list[dict[str, object]]]:
    return {"auto": [
        {"op": "pivot_table", "source": f"Data!{REF}", "destination": "Pivot!A3", "name": "PT",
         "values": [{"field": "Amount", "function": "sum"}]},
        {"op": "person", "message": MESSAGE, "expect": EXPECT},
        {"op": "save_as", "name": "auto.grouped.xlsx", "format": "xlsx"},
        {"op": "copy_range", "range": f"Next!{REF}", "destination": "Data!A1"},
        {"op": "refresh_pivot", "pivot": "PT"},
    ]}  # fmt: skip


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder (it waits for a person)."""
    purpose = (
        f"{SUITE}: open a workbook, build a pivot table, a person adds a date field from the "
        "field list, save a copy, copy a changed source over the pivot's source, refresh the "
        "pivot table and save an .xlsx copy"
    )
    base = out / f"{job_id}.bases" / "pivot_autogroup.xlsx"
    base.parent.mkdir(parents=True, exist_ok=True)
    _book(base)
    return apply_job.write(job_id, out, purpose, _steps(), base)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_autogroup.tsv``, its job, and the kept grouped copy."""
    grouped = result / "artifacts" / "auto.grouped.xlsx"
    if grouped.exists():
        kept = pivot_group.FILES / "auto.grouped.xlsx"
        kept.write_bytes(strip(anonymous(grouped.read_bytes())))
    method = [
        "method: the job beside this file opens the base (built by capture/pivot_autogroup.py),",
        "  builds a pivot table (pivot_table), waits for a person to tick a date field in the",
        "  field list (person), saves the grouped copy (kept as",
        "  tests/files/pivot_group/auto.grouped.xlsx), copies a changed source over the pivot's",
        "  source, refreshes it (copy_range, refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_autogroup.py", method, job, result, _steps(),
                          pivot_refresh.records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
