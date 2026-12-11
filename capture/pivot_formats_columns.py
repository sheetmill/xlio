"""What Excel writes refreshing pivot tables with two data fields among the column fields whose
cells carry pivot formats, ``collapsedLevelsAreSubtotals`` among them.

    uv run python -m capture.pivot_formats_columns write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_formats_columns read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_formats_columns mac                      # <suite>.tsv

Each case's base is a table of capture ``pivot_options`` (``tests/files/pivot_options/``: ``rc``,
Region and Product on the rows, Year and the values field on the columns, Sum and Count of
Amount; ``cc``, Product on the rows, Region, Year and the values field on the columns, Count and
Sum of Amount), in tabular form where the case says so (as ``capture/pivot_tabular.py`` writes
it), with a format (a fill) as ``capture/pivot_formats.py`` writes its templates: values records
with ``collapsedLevelsAreSubtotals`` (as Excel writes it on the records it makes) naming a
column item, a data field or both, labels of a data field or a column item, a subtotal's label.
Each case is opened, its pivot table refreshed (on Windows by the job's ``refresh_pivot``, an
operation listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case:
the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them, and
each cell's format resolved (``capture.pivot_formats.records``).
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, cli, pivot_formats, pivot_options, pivot_tabular, pivot_totals
from capture.pivot_formats import Area

SUITE = "pivot_formats_columns"
_V = 4294967294  # the values field, as a reference names it
_CL = 'outline="0" collapsedLevelsAreSubtotals="1" fieldPosition="0"'
_DAT = 'outline="0" fieldPosition="0"'
_LAB = 'dataOnly="0" labelOnly="1" outline="0" fieldPosition="0"'
_SUB = 'defaultSubtotal="1"'
REGION, PRODUCT, YEAR = 0, 1, 2
# case: (base, its area, tabular)
CASES: dict[str, tuple[str, Area, bool]] = {
    "rc_cl_year": ("rc", (_CL, [(_V, None, 'selected="0"'), (YEAR, [0], 'selected="0"')]), False),
    "rc_cl_v1": ("rc", (_CL, [(_V, [1], 'selected="0"')]), False),
    "rc_cl_year_v": ("rc", (_CL, [(_V, [0], 'selected="0"'), (YEAR, [1], 'selected="0"')]),
                     False),
    "rc_cl_rows": ("rc", (_CL, [(REGION, [0], 'selected="0"'), (_V, [1], 'selected="0"')]),
                   False),
    "rc_cl_v1_tab": ("rc", (_CL, [(_V, [1], 'selected="0"')]), True),
    "rc_dat_year": ("rc", (_DAT, [(YEAR, [1], "")]), False),
    "rc_lab_v": ("rc", (_LAB, [(_V, [1], "")]), False),
    "rc_lab_year": ("rc", (_LAB, [(YEAR, [0], "")]), False),
    "cc_cl_region": ("cc", (_CL, [(_V, None, 'selected="0"'), (REGION, [1], 'selected="0"')]),
                     False),
    "cc_cl_v0": ("cc", (_CL, [(_V, [0], 'selected="0"')]), False),
    "cc_cl_region_year": ("cc", (_CL, [(_V, [1], 'selected="0"'), (REGION, [0], 'selected="0"'),
                                       (YEAR, [1], 'selected="0"')]), False),
    "cc_sub_lab": ("cc", (_LAB, [(REGION, [2], _SUB)]), False),
    "cc_dat_region": ("cc", (_DAT, [(REGION, [0], "")]), False),
    "cc_cl_region_tab": ("cc", (_CL, [(_V, None, 'selected="0"'), (REGION, [1], 'selected="0"')]),
                         True),
}  # fmt: skip


def _base(case: str) -> bytes:
    base, area, tabular = CASES[case]
    data = pivot_formats.template("compact", [("red", area)], {},
                                  base=pivot_options.FILES / f"{base}.xlsx")  # fmt: skip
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
        f"{SUITE}: open a workbook whose pivot table has two data fields among its column fields "
        "and a pivot format, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_formats_columns.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_formats_columns.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_formats_columns.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_formats_columns.tsv``."""
    method = (
        "each case's base (written by capture/pivot_formats_columns.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_formats_columns.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
