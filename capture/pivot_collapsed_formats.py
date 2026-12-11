"""What Excel writes refreshing pivot tables with a collapsed item whose cells carry pivot formats.

    uv run python -m capture.pivot_collapsed_formats write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_collapsed_formats read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_collapsed_formats mac                      # <suite>.tsv

Each case's base is table ``r1`` of capture ``pivot_options`` (``tests/files/pivot_options/``:
Region and Product on the rows, Year on the columns, Sum of Amount) with Region's item East
collapsed (``sd="0"``, as Collapse writes it), in tabular form where the case says so (as
``capture/pivot_tabular.py`` writes it), with a format (a fill, as ``capture/pivot_formats.py``
writes its templates): East's label or values, Product's labels or values (items under East
hidden), every value, the grand row. Each case is opened, its pivot table refreshed (on Windows
by the job's ``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case:
the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them, and
each cell's format resolved (``capture.pivot_formats.records``).
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import (
    apply_job,
    cli,
    pivot_formats,
    pivot_options,
    pivot_tabular,
    pivot_totals,
)
from capture.pivot_formats import Area

SUITE = "pivot_collapsed_formats"
_LAB = 'dataOnly="0" labelOnly="1" fieldPosition="0"'
_DAT = 'collapsedLevelsAreSubtotals="1" fieldPosition="0"'
_AREAS: dict[str, Area] = {
    "lab_east": (_LAB, [(0, [0], "")]),
    "lab_west": (_LAB, [(0, [1], "")]),
    "lab_product": (_LAB, [(1, [0], "")]),
    "dat_east": (_DAT, [(0, [0], "")]),
    "dat_product": (_DAT, [(1, [0], "")]),
    "dat_east_a": (_DAT, [(0, [0], 'selected="0"'), (1, [0], "")]),
    "dat_all": ('outline="0" ' + _DAT, []),
    "grandrow": ('grandRow="1" outline="0" fieldPosition="0"', []),
}
_TABULAR = ("lab_east", "lab_product", "dat_east", "dat_all")
# case: (its area, tabular)
CASES: dict[str, tuple[str, bool]] = {
    **{name: (name, False) for name in _AREAS},
    **{f"{name}_tab": (name, True) for name in _TABULAR},
}


def _collapsed(data: bytes) -> bytes:
    """Region's first item, East (shared item 0), collapsed."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                first = rb'(<pivotField axis="axisRow"[^>]*><items count="\d+">)<item x="0"/>'
                part, n = re.subn(first, rb'\1<item x="0" sd="0"/>', part, count=1)
                assert n == 1
            dst.writestr(info, part)
    return out.getvalue()


def _base(case: str) -> bytes:
    name, tabular = CASES[case]
    data = pivot_formats.template("compact", [("red", _AREAS[name])], {},
                                  base=pivot_options.FILES / "r1.xlsx")  # fmt: skip
    data = _collapsed(data)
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


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [{"op": "refresh_pivot", "pivot": "PT"}] for case in CASES}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose pivot table has a collapsed item and a pivot format, "
        "refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_collapsed_formats.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_collapsed_formats.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_collapsed_formats.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_collapsed_formats.tsv``."""
    method = (
        "each case's base (written by capture/pivot_collapsed_formats.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_collapsed_formats.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
