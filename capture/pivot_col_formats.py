"""What Excel writes refreshing pivot tables with two column fields whose cells carry pivot formats.

    uv run python -m capture.pivot_col_formats write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_col_formats read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_col_formats mac                      # <suite>.tsv

Each case's base is table ``c1`` of capture ``pivot_options`` (``tests/files/pivot_options/``:
Product on the rows, Region and Year on the columns, Sum of Amount), in tabular form where the
case says so (as ``capture/pivot_tabular.py`` writes it), with formats (``<formats>``, a fill
each) as ``capture/pivot_formats.py`` writes its templates: labels and values selected by
references to the outer column field, the inner one or both, a subtotal's label, the grand
column, the column fields' buttons, the area right of them, every label. Each case is opened,
its pivot table refreshed (on Windows by the job's ``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case:
the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them, and
each cell's format resolved (``capture.pivot_formats.records``).
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, cli, pivot_formats, pivot_options, pivot_tabular, pivot_totals
from capture.pivot_formats import Area

SUITE = "pivot_col_formats"
_LAB = 'dataOnly="0" labelOnly="1" fieldPosition="0"'
_LAB0 = 'dataOnly="0" labelOnly="1" outline="0" fieldPosition="0"'
_DAT = 'collapsedLevelsAreSubtotals="1" fieldPosition="0"'
REGION, PRODUCT, YEAR = 0, 1, 2  # c1's fields; Region's items East, West, North; years 2023, 2024
_AREAS: dict[str, Area] = {
    "lab_outer": (_LAB, [(REGION, [0], "")]),
    "lab_outer0": (_LAB0, [(REGION, [0], "")]),
    "lab_inner": (_LAB, [(REGION, [0], ""), (YEAR, [1], "")]),
    "lab_inner_any": (_LAB, [(YEAR, [0], "")]),
    "lab_sub": (_LAB, [(REGION, [1], 'defaultSubtotal="1"')]),
    "lab_all": (_LAB0, []),
    "dat_outer": (_DAT, [(REGION, [1], "")]),
    "dat_inner": (_DAT, [(REGION, [1], ""), (YEAR, [0], "")]),
    "dat_year": (_DAT, [(YEAR, [1], "")]),
    "dat_cell": (_DAT, [(PRODUCT, [0], ""), (REGION, [0], ""), (YEAR, [0], "")]),
    "dat_all": ('outline="0" ' + _DAT, []),
    "grandcol_lab": ('dataOnly="0" labelOnly="1" grandCol="1" outline="0" fieldPosition="0"', []),
    "grandcol_dat": ('grandCol="1" outline="0" fieldPosition="0"', []),
    "btn_outer": (
        'field="0" type="button" dataOnly="0" labelOnly="1" outline="0" axis="axisCol" '
        'fieldPosition="0"',
        [],
    ),
    "btn_inner": (
        'field="2" type="button" dataOnly="0" labelOnly="1" outline="0" axis="axisCol" '
        'fieldPosition="1"',
        [],
    ),
    "topright": ('type="topRight" dataOnly="0" labelOnly="1" outline="0" fieldPosition="0"', []),
}
_TABULAR = ("lab_outer", "lab_inner", "lab_sub", "dat_outer", "btn_outer", "btn_inner", "topright")
# case: (its area, tabular)
CASES: dict[str, tuple[str, bool]] = {
    **{name: (name, False) for name in _AREAS},
    **{f"{name}_tab": (name, True) for name in _TABULAR},
}


def _base(case: str) -> bytes:
    name, tabular = CASES[case]
    data = pivot_formats.template("compact", [("red", _AREAS[name])], {},
                                  base=pivot_options.FILES / "c1.xlsx")  # fmt: skip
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
        f"{SUITE}: open a workbook whose pivot table has two column fields and a pivot format, "
        "refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_col_formats.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_col_formats.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_col_formats.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_col_formats.tsv``."""
    method = (
        "each case's base (written by capture/pivot_col_formats.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_col_formats.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
