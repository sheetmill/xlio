"""What Excel writes for two filters of a field beside a slicer, and for a date filter taken away.

    uv run python -m capture.pivot_two_filters write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_two_filters read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_two_filters mac                      # <suite>.tsv

Made, kept (``tests/files/pivot_two_filters/<case>.before.xlsx``) and recorded as
``capture/pivot_slicer_filters.py`` makes its own, over the same source. East and West alone have
no ``o`` and no blank Product; East has the larger total, and no banana. The cases ``whole*`` have
a date filter with whole days, cleared before the copy is kept or not, and no slicer.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_refresh, pivot_totals
from capture import pivot_slicer_filters as one
from capture import pivot_slicers as slicers
from capture.fixtures import strip
from capture.pivot_load import anonymous

SUITE = "pivot_two_filters"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
_case, _slicer, _filter = slicers._case, slicers._slicer, one._filter
_LABEL = _filter("Region", "caption_does_not_contain", "o")
_OVER = _filter("Region", "value_is_greater_than", 45, data_field=one.SUM)
_FIRST = _filter("Date", "top_count", 1, data_field=one.SUM)

CASES: dict[str, dict[str, Any]] = {
    "label_value": _case(_LABEL, _OVER, _slicer("Product")),
    "label_top": _case(_LABEL, one._TOP, _slicer("Product")),
    "dates_top": _case(one._DATES, _FIRST, _slicer("Product"), rows=["Date"]),
    "own": _case(_LABEL, _OVER, _slicer("Region"), _slicer("Product")),
    "whole": _case(one._DATES, rows=["Date"]),
    "whole_cleared": _case(one._DATES, {"op": "pivot_filter", "pivot": "PT", "field": "Date",
                                        "clear": "date"}, rows=["Date"]),
}  # fmt: skip
records = slicers.records


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, build a pivot table, filter a field twice and add slicers, or "
        "clear a filter, save a copy, copy a changed source over the pivot's source, refresh the "
        "pivot table and save an .xlsx copy"
    )
    base = out / f"{job_id}.base.xlsx"
    out.mkdir(parents=True, exist_ok=True)
    pivot_refresh._book(base, slicers._DATA)
    return apply_job.write(job_id, out, purpose, one._steps(CASES), base)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_two_filters.tsv``, its job, and the kept builds."""
    FILES.mkdir(parents=True, exist_ok=True)
    for k, name in enumerate(CASES):
        path = result / "artifacts" / f"case{k:02d}.before.xlsx"
        if path.exists():
            (FILES / f"{name}.before.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of one base (built by",
        "  capture/pivot_slicers.py), builds the case's pivot table, filters a field twice or",
        "  clears its filter and adds the slicers (pivot_table, pivot_filter, slicer), saves a",
        "  copy (kept stripped as tests/files/pivot_two_filters/<case>.before.xlsx), copies the",
        "  changed source over the pivot's source, refreshes the pivot table and saves an .xlsx",
        "  copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_two_filters.py", method, job, result,
                          one._steps(CASES), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_two_filters.tsv``, from the kept builds."""
    method = (
        "each case's copy kept from the Windows job (tests/files/pivot_two_filters/"
        "<case>.before.xlsx) opened, the changed source copied over the pivot's source and the "
        "pivot table refreshed through AppleScript (copy range, refresh table), and an .xlsx "
        "copy saved"
    )
    cases = [c for c in CASES if (FILES / f"{c}.before.xlsx").exists()]
    return pivot_totals.mac_refreshes(
        SUITE, "capture/pivot_two_filters.py", cases,
        lambda case: (FILES / f"{case}.before.xlsx").read_bytes(), one.ref, method,
        records, '"PT"',
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
