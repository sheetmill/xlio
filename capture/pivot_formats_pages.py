"""What Excel writes refreshing pivot tables with formats of their own and page fields.

    uv run python -m capture.pivot_formats_pages write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_formats_pages read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_formats_pages mac                      # <suite>.tsv

Format records of the shapes ``capture/pivot_formats.py`` writes (the whole table, values,
labels, the grand row, the origin, the top right, buttons) written into tables Excel built with
page fields (capture ``pivot_pages``: ``tests/files/pivot_pages/<case>.before.xlsx``; case
``page_col``: Region on the rows, Channel on the columns, Product a page field; ``pages``: Region
on the rows, Channel and Product page fields). Each case's template is opened, ``Next`` copied
over ``Data`` and the table refreshed: on Windows by the job's ``copy_range`` and
``refresh_pivot``, operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript (copy range, refresh table), and an ``.xlsx`` copy saved.
Recorded per case: sheet ``Pivot``'s cells with their formats resolved
(``capture.pivot_formats.records``).
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, cli, pivot_pages, pivot_totals
from capture.pivot_formats import _DAT, _LAB, Area, records, template

SUITE = "pivot_formats_pages"
_BOTH = 'dataOnly="0" outline="0" fieldPosition="0"'
_LABELS = 'dataOnly="0" labelOnly="1" outline="0" fieldPosition="0"'
# case: (the pivot_pages base, its template's format records)
CASES: dict[str, tuple[str, list[tuple[str, Area]]]] = {
    "pc_all_both": ("page_col", [("red", ('type="all" ' + _BOTH, []))]),
    "pc_all_labels": ("page_col", [("red", ('type="all" ' + _LABELS, []))]),
    "pc_values": ("page_col", [("red", ('outline="0" ' + _DAT, []))]),
    "pc_origin": ("page_col", [("red", ('type="origin" ' + _LABELS, []))]),
    "pc_topright": ("page_col", [("red", ('type="topRight" ' + _LABELS, []))]),
    "pc_row_label": ("page_col", [("red", (_LAB, [(0, [0], "")]))]),
    "pc_col_label": ("page_col", [("red", (_LAB, [(2, [1], "")]))]),
    "pc_grand_row": ("page_col", [("red", ('grandRow="1" ' + _BOTH, []))]),
    "pc_grand_col": ("page_col", [("red", ('grandCol="1" ' + _LABELS, []))]),
    "pc_row_button": ("page_col", [("red", ('field="0" type="button" axis="axisRow" ' + _LABELS,
                                            []))]),
    "pc_col_button": ("page_col", [("red", ('field="2" type="button" axis="axisCol" ' + _LABELS,
                                            []))]),
    "p2_all_both": ("pages", [("red", ('type="all" ' + _BOTH, []))]),
    "p2_row_label": ("pages", [("red", (_LAB, [(0, [2], "")]))]),
    "p2_values": ("pages", [("red", ('outline="0" ' + _DAT, []))]),
}  # fmt: skip


def _base(case: str) -> bytes:
    built, formats = CASES[case]
    return template("compact", formats, {}, base=pivot_pages.FILES / f"{built}.before.xlsx")


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {
        case: [
            {"op": "copy_range", "range": f"Next!{pivot_pages.REF}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
        for case in CASES
    }


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose pivot table has page fields and formats of its own, "
        "copy a changed source over the pivot's source, refresh the pivot table and save an "
        ".xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_formats_pages.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's template (written by",
        "  capture/pivot_formats_pages.py), copies a changed source over the pivot's source,",
        "  refreshes the pivot table (copy_range, refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_formats_pages.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_formats_pages.tsv``."""
    method = (
        "each case's template (written by capture/pivot_formats_pages.py into a pivot table "
        "Excel built with page fields) opened, the changed source copied over the pivot's source "
        "and the pivot table refreshed through AppleScript (copy range, refresh table), and an "
        ".xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_formats_pages.py", list(CASES),
                                      _base, lambda _: pivot_pages.REF, method,
                                      records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
