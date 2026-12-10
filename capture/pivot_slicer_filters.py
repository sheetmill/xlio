"""What Excel writes refreshing pivot tables with slicers beside label, value and date filters.

    uv run python -m capture.pivot_slicer_filters write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_slicer_filters read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_slicer_filters mac                      # <suite>.tsv

Made as ``capture/pivot_slicers.py`` makes its own, over its source: the job builds the pivot
table, filters a field through the object model (``pivot_filter``), adds the slicers and chooses in
them, saves a copy (kept stripped as ``tests/files/pivot_slicer_filters/<case>.before.xlsx``),
copies the changed source over the pivot's and refreshes. On the Mac each kept copy is refreshed
through AppleScript. Recorded as there. The Amounts make each question show: the Region with the
largest total is South, and East among the pears.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_refresh, pivot_totals
from capture import pivot_slicers as slicers
from capture.fixtures import strip
from capture.pivot_load import anonymous

SUITE = "pivot_slicer_filters"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
SUM = "Sum of Amount"
_case, _slicer, _select = slicers._case, slicers._slicer, slicers._select


def _filter(field: str, kind: str, *values: Any, **more: Any) -> dict[str, object]:
    given = {f"value{k + 1}": v for k, v in enumerate(values)}
    return {"op": "pivot_filter", "pivot": "PT", "field": field, "type": kind, **given, **more}


_TOP = _filter("Region", "top_count", 1, data_field=SUM)
_DATES = _filter("Date", "date_between", "2024-03-01", "2024-12-31", whole_day=True)

CASES: dict[str, dict[str, Any]] = {
    # on another field than the slicer's
    "label": _case(_filter("Region", "caption_contains", "t"), _slicer("Product")),
    "value": _case(_filter("Region", "value_is_greater_than", 45, data_field=SUM),
                   _slicer("Product")),
    "value_chosen": _case(_filter("Region", "value_is_greater_than", 15, data_field=SUM),
                          _slicer("Product"), _select("Product", "pear")),
    "top": _case(_TOP, _slicer("Product")),
    # is the largest Region the pears' (East), and which Products have data then
    "top_chosen": _case(_TOP, _slicer("Product"), _select("Product", "pear")),
    "top_two_slicers": _case(_TOP, _slicer("Product"), _slicer("Code"),
                             _select("Product", "pear")),
    "dates": _case(_DATES, _slicer("Product"), rows=["Region", "Date"]),
    "top_inner": _case(_filter("Product", "top_count", 1, data_field=SUM), _slicer("Code"),
                       rows=["Region", "Product"]),
    "top_columns": _case(_TOP, _slicer("Code"), columns=["Product"]),
    "off_axis": _case(_filter("Region", "caption_equals", "South"), _slicer("Code"),
                      rows=["Product"]),
    # on the slicer's own field
    "own_label": _case(_filter("Region", "caption_contains", "t"), _slicer("Region"),
                       _slicer("Product")),
    "own_value": _case(_filter("Region", "value_is_greater_than", 45, data_field=SUM),
                       _slicer("Region"), _slicer("Product")),
    "own_top": _case(_TOP, _slicer("Region"), _slicer("Product")),
    "own_top_chosen": _case(_TOP, _slicer("Region"), _slicer("Product"),
                            _select("Region", "East", "West")),
    "own_dates": _case(_DATES, _slicer("Date"), _slicer("Product"), rows=["Date"]),
}  # fmt: skip


def ref(case: str) -> str:
    """The source's range."""
    return slicers.REF


records = slicers.records


def _steps(cases: dict[str, dict[str, Any]] = CASES) -> dict[str, list[dict[str, object]]]:
    out: dict[str, list[dict[str, object]]] = {}
    for k, (name, case) in enumerate(cases.items()):
        build: dict[str, object] = {
            "op": "pivot_table", "source": f"Data!{slicers.REF}", "destination": "Pivot!A3",
            "name": "PT", "values": [{"field": "Amount", "function": "sum"}],
        }  # fmt: skip
        build |= {axis: case[axis] for axis in ("rows", "columns", "filters") if case[axis]}
        out[name] = [
            build,
            *case["steps"],
            {"op": "save_as", "name": f"case{k:02d}.before.xlsx", "format": "xlsx"},
            {"op": "copy_range", "range": f"Next!{slicers.REF}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, build a pivot table, filter a field, add slicers to it and "
        "choose items in them and save a copy, copy a changed source over the pivot's source, "
        "refresh the pivot table and save an .xlsx copy"
    )
    base = out / f"{job_id}.base.xlsx"
    out.mkdir(parents=True, exist_ok=True)
    pivot_refresh._book(base, slicers._DATA)
    return apply_job.write(job_id, out, purpose, _steps(), base)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_slicer_filters.tsv``, its job, and the kept builds."""
    FILES.mkdir(parents=True, exist_ok=True)
    for k, name in enumerate(CASES):
        path = result / "artifacts" / f"case{k:02d}.before.xlsx"
        if path.exists():
            (FILES / f"{name}.before.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of one base (built by",
        "  capture/pivot_slicers.py), builds the case's pivot table, filters a field, adds the",
        "  slicers and chooses in them (pivot_table, pivot_filter, slicer, slicer_select), saves a",
        "  copy (kept stripped as tests/files/pivot_slicer_filters/<case>.before.xlsx), copies the",
        "  changed source over the pivot's source, refreshes the pivot table and saves an .xlsx",
        "  copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_slicer_filters.py", method, job, result, _steps(),
                          records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_slicer_filters.tsv``, from the kept builds."""
    method = (
        "each case's copy kept from the Windows job (tests/files/pivot_slicer_filters/"
        "<case>.before.xlsx) opened, the changed source copied over the pivot's source and the "
        "pivot table refreshed through AppleScript (copy range, refresh table), and an .xlsx "
        "copy saved"
    )
    cases = [c for c in CASES if (FILES / f"{c}.before.xlsx").exists()]
    return pivot_totals.mac_refreshes(
        SUITE, "capture/pivot_slicer_filters.py", cases,
        lambda case: (FILES / f"{case}.before.xlsx").read_bytes(), ref, method,
        records, '"PT"',
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
