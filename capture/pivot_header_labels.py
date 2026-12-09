"""What Excel writes in a pivot table's header cells, by its fields' forms.

    uv run python -m capture.pivot_header_labels write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_header_labels read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_header_labels mac                      # <suite>.tsv

Each base holds the source on sheet ``Data`` (Region, Product, Channel, Size, Amount, Units) and
the changed source on ``Next``. On Windows the job's ``pivot_table`` builds ``PT`` at
``Pivot!A3``, ``pivot_settings`` sets its form (Report Layout, ``row_axis_layout``) and single
fields' (``compact_row``: Field Settings' "Display labels from the next field in the same column";
``layout_form``), a copy is saved (kept stripped as
``tests/files/pivot_header_labels/<case>.before.xlsx``), ``copy_range`` copies ``Next`` over
``Data``, ``refresh_pivot`` refreshes ``PT`` and an ``.xlsx`` copy is saved, operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md.
On the Mac each kept copy is refreshed through AppleScript as in ``capture/pivot_totals.py``.
Recorded per case as in ``capture/pivot_options.py``.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_options, pivot_refresh, pivot_totals
from capture.fixtures import strip
from capture.pivot_load import anonymous

SUITE = "pivot_header_labels"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
BEFORE: list[list[Any]] = [
    ["Region", "Product", "Channel", "Size", "Amount", "Units"],
    ["East", "Apple", "Web", "L", 10, 1], ["East", "Banana", "Store", "S", 20, 2],
    ["West", "Apple", "Store", "L", 30, 3], ["West", "Banana", "Web", "S", 40, 4],
    ["North", "Apple", "Web", "S", 50, 5], ["North", "Banana", "Web", "L", 60, 6],
    ["East", "Apple", "Store", "S", 70, 7],
]  # fmt: skip
AFTER = [r[:] for r in BEFORE]
AFTER[5][0] = AFTER[6][0] = "South"
AFTER[2][2] = "Phone"
REF = pivot_refresh._ref(BEFORE)
_TWO = ["Region", "Product"]
_OUT: dict[str, Any] = {"row_axis_layout": "outline"}
_TAB: dict[str, Any] = {"row_axis_layout": "tabular"}


def _case(rows: list[str], columns: list[str], *settings: dict[str, Any], values: int = 1,
          pages: tuple[str, ...] = ()) -> dict[str, Any]:  # fmt: skip
    data = [{"field": f, "function": "sum"} for f in ("Amount", "Units")[:values]]
    return {"rows": rows, "columns": columns, "filters": list(pages), "values": data,
            "settings": list(settings)}  # fmt: skip


def _compact(field: str, on: bool = True) -> dict[str, Any]:
    return {"field": field, "compact_row": on}


CASES: dict[str, dict[str, Any]] = {
    # Report Layout > Show in Outline Form: every field not compact
    "out_one": _case(["Region"], ["Channel"], _OUT),
    "out_rows": _case(_TWO, ["Channel"], _OUT),
    "out_columns": _case(["Region"], ["Channel", "Size"], _OUT),
    "out_both": _case(_TWO, ["Channel", "Size"], _OUT),
    "out_values": _case(_TWO, ["Channel"], _OUT, values=2),
    "out_values_both": _case(_TWO, ["Channel", "Size"], _OUT, values=2),
    "out_values_first": _case(["Region"], ["Channel"], _OUT, {"values_position": 1}, values=2),
    "out_values_alone": _case(_TWO, [], _OUT, values=2),
    "out_columns_only": _case([], ["Channel"], _OUT),
    "out_page": _case(_TWO, ["Channel"], _OUT, pages=("Size",)),
    "out_bottom": _case(_TWO, ["Channel"], _OUT,
                        {"field": "Region", "subtotal_location": "bottom"}),
    "out_no_subtotals": _case(_TWO, ["Channel"], _OUT, {"field": "Region", "subtotals": []}),
    # one field compact beside others not, and the other way round
    "out_column_compact": _case(_TWO, ["Channel"], _OUT, _compact("Channel")),
    "out_outer_compact": _case(_TWO, ["Channel"], _OUT, _compact("Region")),
    "out_inner_compact": _case(_TWO, ["Channel"], _OUT, _compact("Product")),
    "out_inner_compact_alone": _case(_TWO, [], _OUT, _compact("Product")),
    "out_rows_compact": _case(_TWO, ["Channel"], _OUT, _compact("Region"), _compact("Product")),
    "cmp_column_not": _case(_TWO, ["Channel"], _compact("Channel", False)),
    "cmp_outer_not": _case(_TWO, ["Channel"], _compact("Region", False)),
    "cmp_inner_not": _case(_TWO, ["Channel"], _compact("Product", False)),
    "cmp_rows_not": _case(_TWO, ["Channel"], _compact("Region", False),
                          _compact("Product", False)),
    "cmp_rows_not_alone": _case(_TWO, [], _compact("Region", False), _compact("Product", False)),
    "cmp_columns_one": _case(["Region"], ["Channel", "Size"], _compact("Channel", False)),
    "cmp_all_not": _case(_TWO, ["Channel"], _compact("Region", False), _compact("Product", False),
                         _compact("Channel", False)),
    # tabular beside outline
    "tab": _case(_TWO, ["Channel"], _TAB),
    "tab_outer_outline": _case(_TWO, ["Channel"], _TAB,
                               {"field": "Region", "layout_form": "outline"}),
    "tab_inner_outline": _case(_TWO, ["Channel"], _TAB,
                               {"field": "Product", "layout_form": "outline"}),
    "out_outer_tabular": _case(_TWO, ["Channel"], _OUT,
                               {"field": "Region", "layout_form": "tabular"}),
    "out_inner_tabular": _case(_TWO, ["Channel"], _OUT,
                               {"field": "Product", "layout_form": "tabular"}),
    "out_inner_tabular_alone": _case(_TWO, [], _OUT,
                                     {"field": "Product", "layout_form": "tabular"}),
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
    """``tests/captures/windows/pivot_header_labels.tsv``, its job, and the kept builds."""
    FILES.mkdir(parents=True, exist_ok=True)
    for k, name in enumerate(CASES):
        path = result / "artifacts" / f"case{k:02d}.before.xlsx"
        if path.exists():
            (FILES / f"{name}.before.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_header_labels.py), builds the pivot table, sets its form (pivot_table,",
        "  pivot_settings), saves a copy (kept stripped as",
        "  tests/files/pivot_header_labels/<case>.before.xlsx), copies the changed source over",
        "  the pivot's source, refreshes the pivot table and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_header_labels.py", method, job, result, _steps(),
                          records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_header_labels.tsv``, from the kept builds."""
    method = (
        "each case's copy kept from the Windows job (tests/files/pivot_header_labels/"
        "<case>.before.xlsx) opened, the changed source copied over the pivot's source and the "
        "pivot table refreshed through AppleScript (copy range, refresh table), and an .xlsx "
        "copy saved"
    )
    return pivot_totals.mac_refreshes(
        SUITE, "capture/pivot_header_labels.py",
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
