"""What Excel writes refreshing pivot tables whose formats carry inner borders, name the values
field's button, or name items of a sorted field that move.

    uv run python -m capture.pivot_more_formats write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_more_formats read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_more_formats mac                      # <suite>.tsv

Bases: the template base of capture ``pivot_formats`` (``tests/files/pivot_formats/base.xlsx``:
Region and Product on the rows, Year on the columns, Sum of Amount; sheet ``Next`` the source with
Region's North gone and South new), Region sorted ascending where the case says so
(``sortType="ascending"``, as Sort A to Z writes it), and the ``values`` build of capture
``pivot_layouts`` (``tests/files/pivot_layouts/``: Region on the rows, two data fields), its values
on the rows in tabular form where the case says so (as ``capture/pivot_layouts.py`` and
``capture/pivot_tabular.py`` write them). Each has a format as ``capture/pivot_formats.py``
writes its templates: a border with inner lines (``<vertical>``, ``<horizontal>``), the values
field's button (``field="-2"``), West's label or values. Each case is opened, on the ``base.xlsx``
cases ``Next`` copied over ``Data``, the table refreshed (on Windows by the job's ``copy_range``
and ``refresh_pivot``, operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript, copy range and refresh table) and an ``.xlsx`` copy saved.
Recorded per case: the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py``
records them, and each cell's format resolved (``capture.pivot_formats.records``).
"""

from __future__ import annotations

import io
import re
import tempfile
import zipfile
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

SUITE = "pivot_more_formats"
_LAB = 'dataOnly="0" labelOnly="1" fieldPosition="0"'
_DAT = 'collapsedLevelsAreSubtotals="1" fieldPosition="0"'
_V = 4294967294  # the values field, as a reference names it
# case: (base, its dxf, its area, tabular, Region sorted)
CASES: dict[str, tuple[str, str, Area, bool, bool]] = {
    "inner_lab": ("base", "box_inner", (_LAB, [(0, None, "")]), False, False),
    "inner_lab_tab": ("base", "box_inner", (_LAB, [(0, None, "")]), True, False),
    "inner_all": ("base", "box_inner", ('outline="0" ' + _DAT, []), False, False),
    "inner_only": ("base", "inner_only", ('outline="0" ' + _DAT, []), False, False),
    "vbtn_rows_tab": ("values", "red", ('field="-2" type="button" dataOnly="0" labelOnly="1" '
                                        'outline="0" axis="axisRow" fieldPosition="1"', []),
                      True, False),
    "vbtn_cols": ("values", "red", ('field="-2" type="button" dataOnly="0" labelOnly="1" '
                                    'outline="0" axis="axisCol" fieldPosition="0"', []),
                  False, False),
    "sort_lab_west": ("base", "red", (_LAB, [(0, [2], "")]), False, True),
    "sort_dat_west": ("base", "red", (_DAT, [(0, [2], "")]), False, True),
    "sort_lab_east": ("base", "red", (_LAB, [(0, [0], "")]), False, True),
}  # fmt: skip


def _sorted(data: bytes) -> bytes:
    """Region (the first row field) sorted ascending."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                part, n = re.subn(rb'<pivotField axis="axisRow" showAll="0">',
                                  rb'<pivotField axis="axisRow" showAll="0" sortType="ascending">',
                                  part, count=1)  # fmt: skip
                assert n == 1
            dst.writestr(info, part)
    return out.getvalue()


def _base(case: str) -> bytes:
    base, dxf, area, tabular, sort = CASES[case]
    if base == "base":
        data = pivot_formats.template("compact", [(dxf, area)], {})
        if sort:
            data = _sorted(data)
    else:
        built = (pivot_layouts.FILES / "values.built.xlsx").read_bytes()
        if tabular:  # the values on the rows (capture pivot_layouts, rows_values_tab)
            built = pivot_layouts._values_on_rows(built)
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "base.xlsx"
            path.write_bytes(built)
            data = pivot_formats.template("compact", [(dxf, area)], {}, base=path)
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
    """``tests/captures/windows/pivot_more_formats.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_more_formats.py from a table Excel built), copies Next over Data where",
        "  the case has one, refreshes the pivot table (copy_range, refresh_pivot) and saves an",
        "  .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_more_formats.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_more_formats.tsv``."""
    method = (
        "each case's base (written by capture/pivot_more_formats.py into a pivot table Excel "
        "built) opened, the changed source copied over the pivot's source where the case has "
        "one, the pivot table refreshed through AppleScript (copy range, refresh table), and an "
        ".xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_more_formats.py", list(CASES),
                                      _base, _next, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
