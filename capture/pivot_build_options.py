"""What Excel writes building pivot tables with each setting a build takes, then refreshing them.

    uv run python -m capture.pivot_build_options write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_build_options read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_build_options mac                      # <suite>.tsv

One case per setting of ``xlio.edit.Sheet.add_pivot_table``. Each base (XlsxWriter's, as
``capture/pivot_refresh.py`` writes its own) holds the source on sheet ``Data`` (Region, Product,
Amount, Units; Amount ``#,##0`` where the case says so, one Amount an error where it says so) and
the changed source on ``Next``. On Windows the job's ``pivot_table`` builds ``PT`` at ``Pivot!A3``
(Region on the rows, Product on the columns where the case says so, Sum of Amount), its
``pivot_settings`` applies the case's settings through the object model in the order given (a
data field's function before its caption, where both are set), ``read`` takes the table's cells'
text and values, a copy is saved (kept stripped as
``tests/files/pivot_build_options/<case>.before.xlsx``), ``copy_range`` copies ``Next`` over
``Data``, ``refresh_pivot`` refreshes ``PT`` and an ``.xlsx`` copy is saved, operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md.
On the Mac each kept copy is refreshed through AppleScript as in ``capture/pivot_totals.py``.
Recorded per case: the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py``
records them, and each cell's format resolved (``capture.pivot_formats.records``).
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_options, pivot_refresh, pivot_totals
from capture.fixtures import strip
from capture.pivot_load import anonymous
from capture.pivot_refresh import BASIC, BASIC_AFTER, Err

SUITE = "pivot_build_options"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / "pivot_build_options"
REF = pivot_refresh._ref(BASIC)
ERRORS = [r[:] for r in BASIC]
ERRORS[3][2] = Err("#DIV/0!")
_TWO = [("Amount", "sum"), ("Units", "sum")]


def _case(settings: list[dict[str, Any]], **given: Any) -> dict[str, Any]:
    return {"rows": ["Region"], "cols": ["Product"], "pages": [], "values": [("Amount", "sum")],
            "settings": settings, **given}  # fmt: skip


_NEST = {"rows": ["Region", "Product"], "cols": []}
_DATA = "Sum of Amount"
# case: what pivot_table builds and the settings pivot_settings applies, in order
CASES: dict[str, dict[str, Any]] = {
    "tabular": _case([{"row_axis_layout": "tabular"}], **_NEST),
    "outline": _case([{"row_axis_layout": "outline"}], **_NEST),
    "row_grand_off": _case([{"row_grand": False}]),
    "column_grand_off": _case([{"column_grand": False}]),
    "empty_text": _case([{"null_string": "-", "display_null_string": True}]),
    "empty_off": _case([{"display_null_string": False}]),
    "error_text": _case([{"error_string": "N/A", "display_error_string": True}], data=ERRORS),
    "merge": _case([{"row_axis_layout": "tabular", "merge_labels": True}], **_NEST),
    "style": _case([{"style": "PivotStyleMedium9"}]),
    "values_rows": _case([{"values_orientation": "rows"}], values=_TWO),
    "values_first": _case([{"values_position": 1}], values=_TWO),
    "page_one": _case([{"field": "Product", "current_page": "Apple"}], cols=[],
                      pages=["Product"]),
    "page_multi": _case([{"field": "Product", "multiple_page_items": True}], cols=[],
                        pages=["Product"]),
    "subtotals_none": _case([{"field": "Region", "subtotals": []}], **_NEST),
    "subtotals_two": _case([{"field": "Region", "subtotals": ["sum", "average"]}], **_NEST),
    "subtotal_bottom": _case([{"field": "Region", "subtotal_location": "bottom"}], **_NEST),
    "repeat_labels": _case([{"row_axis_layout": "tabular"},
                            {"field": "Region", "repeat_labels": True}], **_NEST),
    "blank_line": _case([{"field": "Region", "blank_line": True}], **_NEST),
    "show_all": _case([{"field": "Region", "show_all_items": True}], **_NEST),
    "caption": _case([{"field": "Region", "caption": "Area"}]),
    "sort_down": _case([{"field": "Region", "auto_sort": {"order": "descending"}}]),
    "sort_by_values": _case([{"field": "Region",
                              "auto_sort": {"order": "descending", "by": _DATA}}]),
    "fn_product": _case([{"data_field": _DATA, "function": "product"}]),
    "fn_count_nums": _case([{"data_field": _DATA, "function": "count_nums"}]),
    "fn_stdev": _case([{"data_field": _DATA, "function": "stdev"}]),
    "fn_stdevp": _case([{"data_field": _DATA, "function": "stdevp"}]),
    "fn_var": _case([{"data_field": _DATA, "function": "var"}]),
    "fn_varp": _case([{"data_field": _DATA, "function": "varp"}]),
    "fn_caption": _case([{"data_field": _DATA, "function": "average", "caption": "Avg"}]),
    "show_total": _case([{"data_field": _DATA, "calculation": "percent_of_total"}]),
    "show_previous": _case([{"data_field": _DATA, "calculation": "difference_from",
                             "base_field": "Region", "base_item": "(previous)"}]),
    "data_format": _case([{"data_field": _DATA, "number_format": "0.00"}]),
    "source_format": _case([], formats={"C": "#,##0"}),
}  # fmt: skip


def _book(case: str) -> dict[str, Any]:
    spec = CASES[case]
    return {"before": spec.get("data", BASIC), "after": BASIC_AFTER, "cells": {},
            "formats": spec.get("formats", {})}  # fmt: skip


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        pivot_refresh._book(out[case], _book(case))
    return out


def records(data: bytes) -> list[list[str]]:
    return pivot_options.records(data)


def _steps() -> dict[str, list[dict[str, object]]]:
    out: dict[str, list[dict[str, object]]] = {}
    for k, (name, case) in enumerate(CASES.items()):
        build: dict[str, object] = {
            "op": "pivot_table", "source": f"Data!{REF}", "destination": "Pivot!A3",
            "name": "PT", "rows": case["rows"],
            "values": [{"field": f, "function": fn} for f, fn in case["values"]],
        }  # fmt: skip
        if case["cols"]:
            build["columns"] = case["cols"]
        if case["pages"]:
            build["filters"] = case["pages"]
        steps: list[dict[str, object]] = [build]
        if case["settings"]:
            steps.append({"op": "pivot_settings", "pivot": "PT", "settings": case["settings"]})
        steps += [
            {"op": "read", "range": "Pivot!A1:H14", "props": ["text", "value2"]},
            {"op": "save_as", "name": f"case{k:02d}.before.xlsx", "format": "xlsx"},
            {"op": "copy_range", "range": f"Next!{REF}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
        out[name] = steps
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, build a pivot table, apply settings to it and save a copy, "
        "copy a changed source over the pivot's source, refresh the pivot table and save an "
        ".xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_build_options.tsv``, its job, and the kept builds."""
    FILES.mkdir(parents=True, exist_ok=True)
    for k, name in enumerate(CASES):
        path = result / "artifacts" / f"case{k:02d}.before.xlsx"
        if path.exists():
            (FILES / f"{name}.before.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_build_options.py), builds the pivot table, applies the case's settings",
        "  (pivot_table, pivot_settings), reads its cells, saves a copy (kept stripped as",
        "  tests/files/pivot_build_options/<case>.before.xlsx), copies the changed source over",
        "  the pivot's source, refreshes the pivot table and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_build_options.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_build_options.tsv``, from the kept builds."""
    method = (
        "each case's copy kept from the Windows job (tests/files/pivot_build_options/"
        "<case>.before.xlsx) opened, the changed source copied over the pivot's source and the "
        "pivot table refreshed through AppleScript (copy range, refresh table), and an .xlsx "
        "copy saved"
    )
    return pivot_totals.mac_refreshes(
        SUITE, "capture/pivot_build_options.py", list(CASES),
        lambda case: (FILES / f"{case}.before.xlsx").read_bytes(), lambda _: REF, method,
        records,
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
