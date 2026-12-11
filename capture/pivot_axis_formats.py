"""What Excel writes refreshing pivot tables without row fields or without column fields, with
pivot formats, and without row fields beside two data fields.

    uv run python -m capture.pivot_axis_formats write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_axis_formats read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_axis_formats mac                      # <suite>.tsv

Bases: ``rows``, the ``columns`` build of capture ``pivot_layouts`` (``tests/files/pivot_layouts/``:
Region on the rows, Channel on the columns, one data field) with Channel taken off the columns;
``cols``, the same build with Region taken off the rows; ``two`` and ``two_cc``, tables ``rc`` and
``cc`` of capture ``pivot_options`` (``tests/files/pivot_options/``: two data fields, the values
field among the column fields) with their row fields taken off. A field is taken off as the field
list's unticking writes it (as ``capture/pivot_layouts.py`` does): its axis list gone, the field
off the axis, one line. Formats (a fill each) are written as ``capture/pivot_formats.py`` writes
its templates; tabular form as ``capture/pivot_tabular.py`` writes it. Each case is opened, its
pivot table refreshed (on Windows by the job's ``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case:
the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them, and
each cell's format resolved (``capture.pivot_formats.records``).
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

SUITE = "pivot_axis_formats"
_LAB = 'dataOnly="0" labelOnly="1" fieldPosition="0"'
_DAT = 'collapsedLevelsAreSubtotals="1" fieldPosition="0"'
_AREAS: dict[str, Area] = {
    "topright": ('type="topRight" dataOnly="0" labelOnly="1" outline="0" fieldPosition="0"', []),
    "origin": ('type="origin" dataOnly="0" labelOnly="1" outline="0" fieldPosition="0"', []),
    "all": ('type="all" dataOnly="0" outline="0" fieldPosition="0"', []),
    "plain": ("", []),
    "dat_all": ('outline="0" ' + _DAT, []),
    "grandcol_lab": ('dataOnly="0" labelOnly="1" grandCol="1" outline="0" fieldPosition="0"', []),
    "grandcol_lab_axis": (
        'dataOnly="0" labelOnly="1" grandCol="1" outline="0" axis="axisCol" fieldPosition="0"',
        [],
    ),
    "grandcol_dat": ('grandCol="1" outline="0" fieldPosition="0"', []),
    "grandcol_both": ('dataOnly="0" grandCol="1" outline="0" fieldPosition="0"', []),
    "grandrow_lab": ('dataOnly="0" labelOnly="1" grandRow="1" outline="0" fieldPosition="0"', []),
    "grandrow_dat": ('grandRow="1" outline="0" fieldPosition="0"', []),
    "lab_col": (_LAB, [(2, [0], "")]),  # Channel's first item
    "btn_col": (
        'field="2" type="button" dataOnly="0" labelOnly="1" outline="0" axis="axisCol" '
        'fieldPosition="0"',
        [],
    ),
}
_ROWS = ("topright", "origin", "all", "plain", "dat_all", "grandcol_lab", "grandcol_lab_axis",
         "grandcol_dat", "grandcol_both")  # fmt: skip
_COLS = ("topright", "origin", "all", "plain", "dat_all", "grandcol_lab", "grandrow_lab",
         "grandrow_dat", "lab_col", "btn_col")  # fmt: skip
# case: (base, its area or None, tabular)
CASES: dict[str, tuple[str, str | None, bool]] = {
    **{f"rows_{a}": ("rows", a, False) for a in _ROWS},
    **{
        f"rows_{a}_tab": ("rows", a, True)
        for a in ("topright", "origin", "plain", "grandcol_lab", "grandcol_dat")
    },
    **{f"cols_{a}": ("cols", a, False) for a in _COLS},
    "two": ("two", None, False),
    "two_tab": ("two", None, True),
    "two_cc": ("two_cc", None, False),
}


def _off(data: bytes, axis: str) -> bytes:
    """Every field taken off ``axis`` (``"Row"`` or ``"Col"``), as the field list's unticking
    writes it."""
    tag = "rowFields" if axis == "Row" else "colFields"
    items = "rowItems" if axis == "Row" else "colItems"
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                if axis == "Col" and b'<field x="-2"/>' in part:
                    raise ValueError("a base whose values field is among its column fields")
                part, n = re.subn(rf"<{tag}\b.*?</{tag}>".encode(), b"", part, flags=re.S)
                assert n == 1
                part, n = re.subn(rf'<pivotField axis="axis{axis}"'.encode(), b"<pivotField", part)
                assert n >= 1
                one = f'<{items} count="1"><i/></{items}>'.encode()
                part, n = re.subn(rf"<{items}\b.*?</{items}>".encode(), one, part, flags=re.S)
                assert n == 1
            dst.writestr(info, part)
    return out.getvalue()


def _base(case: str) -> bytes:
    name, area, tabular = CASES[case]
    if name in ("rows", "cols"):
        data = (pivot_layouts.FILES / "columns.built.xlsx").read_bytes()
        data = _off(data, "Col" if name == "rows" else "Row")
    else:
        data = (pivot_options.FILES / ("rc.xlsx" if name == "two" else "cc.xlsx")).read_bytes()
        data = _off(data, "Row")
    if area is not None:
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "base.xlsx"
            path.write_bytes(data)
            data = pivot_formats.template("compact", [("red", _AREAS[area])], {}, base=path)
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
        f"{SUITE}: open a workbook whose pivot table lacks row or column fields, refresh the "
        "pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_axis_formats.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_axis_formats.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_axis_formats.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_axis_formats.tsv``."""
    method = (
        "each case's base (written by capture/pivot_axis_formats.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_axis_formats.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
