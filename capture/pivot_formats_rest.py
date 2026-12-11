"""What Excel writes refreshing pivot tables whose formats name a field on no axis, or align
their cells otherwise than horizontally.

    uv run python -m capture.pivot_formats_rest write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_formats_rest read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_formats_rest mac                      # <suite>.tsv

Bases: the template base of capture ``pivot_formats`` (``tests/files/pivot_formats/base.xlsx``:
Region and Product on the rows, Year on the columns, Sum of Amount; sheet ``Next`` the source with
Region's North gone and South new), and the ``values`` build of capture ``pivot_layouts``
(``tests/files/pivot_layouts/values.built.xlsx``: Region on the rows, the sum and the count of
Amount, Product and Channel on no axis), in tabular form where the case says so (as
``capture/pivot_tabular.py`` writes it). Each has a format as ``capture/pivot_formats.py``
writes its templates: on ``base.xlsx``, a differential format aligning Region's labels or the
values (text wrapped, centered vertically, Excel's full alignment form, left with an indent); on
the ``values`` build, Product's button, or labels naming Product (an item, with every subtotal
flag, or beside Region's item). Each case is opened, on the ``base.xlsx`` cases ``Next`` copied
over ``Data``, the table refreshed (on Windows by the job's ``copy_range`` and ``refresh_pivot``,
operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript, copy range and refresh table) and an ``.xlsx`` copy saved.
Recorded per case: the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py``
records them, and each cell's format resolved (``capture.pivot_formats.records``).
"""

from __future__ import annotations

import tempfile
from pathlib import Path

from capture import (
    apply_job,
    cli,
    pivot_formats,
    pivot_layouts,
    pivot_options,
    pivot_tabular,
    pivot_totals,
)
from capture.pivot_formats import Area

SUITE = "pivot_formats_rest"
_LAB = 'dataOnly="0" labelOnly="1" fieldPosition="0"'
_LAB0 = 'dataOnly="0" labelOnly="1" outline="0" fieldPosition="0"'
_DAT = 'outline="0" collapsedLevelsAreSubtotals="1" fieldPosition="0"'
_EVERY = " ".join(f'{s}Subtotal="1"' for s in (
    "default", "sum", "countA", "avg", "max", "min", "product", "count", "stdDev", "stdDevP",
    "var", "varP"))  # fmt: skip
ALIGN = {  # the alignments the corpus's differential formats hold
    "wrap": '<dxf><alignment wrapText="1" readingOrder="0"/></dxf>',
    "vcenter": '<dxf><alignment vertical="center" readingOrder="0"/></dxf>',
    "full": ('<dxf><alignment horizontal="general" vertical="bottom" textRotation="0" '
             'wrapText="0" indent="0" justifyLastLine="0" shrinkToFit="0" readingOrder="0"/>'
             "</dxf>"),
    "left3": '<dxf><alignment horizontal="left" indent="3" readingOrder="0"/></dxf>',
}  # fmt: skip
_BUTTON = 'field="1" type="button" dataOnly="0" labelOnly="1" outline="0" fieldPosition="0"'
# case: (base, its dxf, its area, tabular)
CASES: dict[str, tuple[str, str, Area, bool]] = {
    "wrap_lab": ("base", "wrap", (_LAB, [(0, None, "")]), False),
    "wrap_lab_tab": ("base", "wrap", (_LAB0, [(0, None, "")]), True),
    "wrap_dat": ("base", "wrap", (_DAT, []), False),
    "vcenter_lab": ("base", "vcenter", (_LAB, [(0, None, "")]), False),
    "vcenter_dat": ("base", "vcenter", (_DAT, []), False),
    "full_lab": ("base", "full", (_LAB, [(0, None, "")]), False),
    "full_dat": ("base", "full", (_DAT, []), False),
    "left3_lab": ("base", "left3", (_LAB, [(0, None, "")]), False),
    "btn_none_tab": ("values", "red", (_BUTTON, []), True),
    "btn_none": ("values", "red", (_BUTTON, []), False),
    "lab_none_tab": ("values", "red", (_LAB0, [(1, [0], "")]), True),
    "lab_none_sub_tab": ("values", "red", (_LAB0, [(1, [0], _EVERY)]), True),
    "lab_none_row_tab": ("values", "red", (_LAB0, [(0, [0], ""), (1, [0], "")]), True),
}


def _base(case: str) -> bytes:
    base, dxf, area, tabular = CASES[case]
    saved = dict(pivot_formats.DXFS)
    pivot_formats.DXFS.update(ALIGN)  # the template's names for these alignments
    try:
        if base == "base":
            data = pivot_formats.template("compact", [(dxf, area)], {})
        else:
            with tempfile.TemporaryDirectory() as folder:
                path = Path(folder) / "base.xlsx"
                path.write_bytes((pivot_layouts.FILES / "values.built.xlsx").read_bytes())
                data = pivot_formats.template("compact", [(dxf, area)], {}, base=path)
    finally:
        pivot_formats.DXFS.clear()
        pivot_formats.DXFS.update(saved)
    return pivot_tabular.tabular(data) if tabular else data


def records(data: bytes) -> list[list[str]]:
    return pivot_options.records(data)


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _next(case: str) -> str | None:
    """The range copied from ``Next`` before the refresh, or none."""
    return pivot_formats.REF if CASES[case][0] == "base" else None


def _steps() -> dict[str, list[dict[str, object]]]:
    out: dict[str, list[dict[str, object]]] = {}
    for case in CASES:
        copy = _next(case)
        steps: list[dict[str, object]] = []
        if copy is not None:
            steps.append({"op": "copy_range", "range": f"Next!{copy}", "destination": "Data!A1"})
        out[case] = [*steps, {"op": "refresh_pivot", "pivot": "PT"}]
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose pivot table has a pivot format, copy a changed source "
        "over its data where the case has one, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_formats_rest.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_formats_rest.py from a table Excel built), copies Next over Data where",
        "  the case has one, refreshes the pivot table (copy_range, refresh_pivot) and saves an",
        "  .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_formats_rest.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_formats_rest.tsv``."""
    method = (
        "each case's base (written by capture/pivot_formats_rest.py into a pivot table Excel "
        "built) opened, the changed source copied over the pivot's source where the case has "
        "one, the pivot table refreshed through AppleScript (copy range, refresh table), and an "
        ".xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_formats_rest.py", list(CASES),
                                      _base, _next, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
