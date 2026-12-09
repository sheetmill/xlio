"""What Excel writes for pivot tables with three fields on an axis, by their form.

    uv run python -m capture.pivot_three_fields write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_three_fields read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_three_fields mac                      # <suite>.tsv

The source, the operations and the records are ``capture/pivot_header_labels.py``'s: tables Excel
for Windows built with Region, Product and Channel on the rows or the columns, their form,
subtotals' places and layout options set (``pivot_settings``), kept stripped as
``tests/files/pivot_three_fields/<case>.before.xlsx``, then refreshed after their source changed;
on the Mac each kept copy is refreshed through AppleScript.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_options, pivot_refresh, pivot_totals
from capture.fixtures import strip
from capture.pivot_header_labels import AFTER, BEFORE, REF, _case
from capture.pivot_load import anonymous

SUITE = "pivot_three_fields"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
_THREE = ["Region", "Product", "Channel"]
_OUT: dict[str, Any] = {"row_axis_layout": "outline"}
_TAB: dict[str, Any] = {"row_axis_layout": "tabular"}
_BOTTOM: list[dict[str, Any]] = [
    {"field": f, "subtotal_location": "bottom"} for f in _THREE[:2]]  # fmt: skip
_BLANK: list[dict[str, Any]] = [{"field": f, "blank_line": True} for f in _THREE[:2]]
_REPEAT: list[dict[str, Any]] = [{"field": f, "repeat_labels": True} for f in _THREE[:2]]
_VALUES_ROWS: dict[str, Any] = {"values_orientation": "rows"}
CASES: dict[str, dict[str, Any]] = {
    "rows_tab": _case(_THREE, [], _TAB),
    "rows_tab_columns": _case(_THREE, ["Size"], _TAB),
    "rows_tab_two": _case(_THREE, [], _TAB, values=2),
    "rows_tab_values_rows": _case(_THREE, [], _TAB, _VALUES_ROWS, values=2),
    "rows_tab_merge": _case(_THREE, [], _TAB, {"merge_labels": True}),
    "rows_tab_repeat": _case(_THREE, [], _TAB, *_REPEAT),
    "rows_tab_blank": _case(_THREE, [], _TAB, *_BLANK),
    "rows_compact": _case(_THREE, ["Size"], {"row_grand": True}),
    "rows_compact_bottom": _case(_THREE, ["Size"], *_BOTTOM),
    "rows_compact_blank": _case(_THREE, [], *_BLANK),
    "rows_outline": _case(_THREE, ["Size"], _OUT),
    "rows_outline_bottom": _case(_THREE, ["Size"], _OUT, *_BOTTOM),
    "rows_outline_blank": _case(_THREE, [], _OUT, *_BLANK),
    "columns_compact": _case(["Size"], _THREE, {"row_grand": True}),
    "columns_tab": _case(["Size"], _THREE, _TAB),
    "columns_two": _case(["Size"], _THREE, {"row_grand": True}, values=2),
    "columns_two_first": _case(["Size"], _THREE, {"values_position": 1}, values=2),
    "columns_tab_merge": _case(["Size"], _THREE, _TAB, {"merge_labels": True}),
}  # fmt: skip


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        pivot_refresh._book(out[case], {"before": BEFORE, "after": AFTER, "cells": {}})
    return out


def records(data: bytes) -> list[list[str]]:
    return pivot_options.records(data)


def _steps() -> dict[str, list[dict[str, object]]]:
    out: dict[str, list[dict[str, object]]] = {}
    for k, (name, case) in enumerate(CASES.items()):
        build: dict[str, object] = {
            "op": "pivot_table", "source": f"Data!{REF}", "destination": "Pivot!A3",
            "name": "PT", "values": case["values"],
        }  # fmt: skip
        build |= {axis: case[axis] for axis in ("rows", "columns", "filters") if case[axis]}
        out[name] = [
            build,
            {"op": "pivot_settings", "pivot": "PT", "settings": case["settings"]},
            {"op": "save_as", "name": f"case{k:02d}.before.xlsx", "format": "xlsx"},
            {"op": "copy_range", "range": f"Next!{REF}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, build a pivot table, set its and its fields' form and save a "
        "copy, copy a changed source over the pivot's source, refresh the pivot table and save "
        "an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_three_fields.tsv``, its job, and the kept builds."""
    FILES.mkdir(parents=True, exist_ok=True)
    for k, name in enumerate(CASES):
        path = result / "artifacts" / f"case{k:02d}.before.xlsx"
        if path.exists():
            (FILES / f"{name}.before.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_three_fields.py), builds the pivot table, sets its form (pivot_table,",
        "  pivot_settings), saves a copy (kept stripped as",
        "  tests/files/pivot_three_fields/<case>.before.xlsx), copies the changed source over",
        "  the pivot's source, refreshes the pivot table and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_three_fields.py", method, job, result, _steps(),
                          records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_three_fields.tsv``, from the kept builds."""
    method = (
        "each case's copy kept from the Windows job (tests/files/pivot_three_fields/"
        "<case>.before.xlsx) opened, the changed source copied over the pivot's source and the "
        "pivot table refreshed through AppleScript (copy range, refresh table), and an .xlsx "
        "copy saved"
    )
    return pivot_totals.mac_refreshes(
        SUITE, "capture/pivot_three_fields.py",
        [c for c in CASES if (FILES / f"{c}.before.xlsx").exists()],
        lambda case: (FILES / f"{case}.before.xlsx").read_bytes(), lambda _: REF, method,
        records,
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
