"""What Excel shows and writes in a pivot table's empty cells for each text set to show there.

    uv run python -m capture.pivot_null_string write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_null_string read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_null_string mac                      # <suite>.tsv

As capture ``pivot_build_options`` (``capture/pivot_build_options.py``) builds its ``empty_text``
case: on Windows the job's ``pivot_table`` builds ``PT`` at ``Pivot!A3`` (Region on the rows,
Product on the columns, Sum of Amount; North has no Apple), ``pivot_settings`` sets the table's
``null_string`` to the case's text and ``display_null_string`` on, ``read`` takes the table's
cells' text and values, a copy is saved (kept stripped as
``tests/files/pivot_null_string/<case>.before.xlsx``), ``copy_range`` copies ``Next`` over
``Data``, ``refresh_pivot`` refreshes ``PT`` and an ``.xlsx`` copy is saved, operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md.
On the Mac each kept copy is refreshed through AppleScript as in ``capture/pivot_totals.py``.
Recorded per case: the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py``
records them, and each cell's format resolved (``capture.pivot_formats.records``).
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, cli, pivot_build_options, pivot_refresh, pivot_totals
from capture.fixtures import strip
from capture.pivot_load import anonymous

SUITE = "pivot_null_string"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / "pivot_null_string"
REF = pivot_build_options.REF
TEXTS = {"x": "x", "na": "n/a", "dash": "-", "dashes": "--", "zero": "0", "empty": ""}
CASES = list(TEXTS)
records = pivot_build_options.records


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        book = {"before": pivot_refresh.BASIC, "after": pivot_refresh.BASIC_AFTER, "cells": {}}
        pivot_refresh._book(out[case], book)
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    out: dict[str, list[dict[str, object]]] = {}
    for k, case in enumerate(CASES):
        out[case] = [
            {"op": "pivot_table", "source": f"Data!{REF}", "destination": "Pivot!A3",
             "name": "PT", "rows": ["Region"], "columns": ["Product"],
             "values": [{"field": "Amount", "function": "sum"}]},
            {"op": "pivot_settings", "pivot": "PT",
             "settings": [{"null_string": TEXTS[case], "display_null_string": True}]},
            {"op": "read", "range": "Pivot!A1:H14", "props": ["text", "value2"]},
            {"op": "save_as", "name": f"case{k:02d}.before.xlsx", "format": "xlsx"},
            {"op": "copy_range", "range": f"Next!{REF}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]  # fmt: skip
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, build a pivot table, set the text its empty cells show and "
        "read its cells, save a copy, copy a changed source over the pivot's source, refresh "
        "the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_null_string.tsv``, its job, and the kept builds."""
    FILES.mkdir(parents=True, exist_ok=True)
    for k, name in enumerate(CASES):
        path = result / "artifacts" / f"case{k:02d}.before.xlsx"
        if path.exists():
            (FILES / f"{name}.before.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_null_string.py), builds the pivot table, sets its null string",
        "  (pivot_table, pivot_settings), reads its cells, saves a copy (kept stripped as",
        "  tests/files/pivot_null_string/<case>.before.xlsx), copies the changed source over",
        "  the pivot's source, refreshes the pivot table and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_null_string.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_null_string.tsv``, from the kept builds."""
    method = (
        "each case's copy kept from the Windows job (tests/files/pivot_null_string/"
        "<case>.before.xlsx) opened, the changed source copied over the pivot's source and the "
        "pivot table refreshed through AppleScript (copy range, refresh table), and an .xlsx "
        "copy saved"
    )
    return pivot_totals.mac_refreshes(
        SUITE, "capture/pivot_null_string.py", CASES,
        lambda case: (FILES / f"{case}.before.xlsx").read_bytes(), lambda _: REF, method,
        records,
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
