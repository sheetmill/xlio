"""What Excel writes refreshing pivot tables with pivot formats naming items when the cache drops
items no longer in the source.

    uv run python -m capture.pivot_missing_formats write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_missing_formats read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_missing_formats mac                      # <suite>.tsv

Each case's base is a template of capture ``pivot_formats``
(``tests/files/pivot_formats/base.xlsx``: Region and Product on the rows, Year on the columns, Sum
of Amount; sheet ``Next`` the source with Region's North gone and South new), its cache dropping
missing items (``missingItemsLimit="0"``, "Number of items to retain per field: None") or keeping
them, with a format (a fill) naming Region's East, North or West, as ``capture/pivot_formats.py``
writes its templates. Each case is opened, ``Next`` copied over ``Data`` and the table refreshed
(on Windows by the job's
``copy_range`` and ``refresh_pivot``, operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript, copy range and refresh table) and an ``.xlsx`` copy saved.
Recorded per case: the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py``
records them, and each cell's format resolved (``capture.pivot_formats.records``).
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, cli, pivot_formats, pivot_options, pivot_totals
from capture.pivot_formats import Area

SUITE = "pivot_missing_formats"
_LAB = 'dataOnly="0" labelOnly="1" fieldPosition="0"'
_DAT = 'collapsedLevelsAreSubtotals="1" fieldPosition="0"'
EAST, NORTH, WEST = 0, 1, 2  # Region's items before the refresh
_AREAS: dict[str, Area] = {
    "lab_east": (_LAB, [(0, [EAST], "")]),
    "lab_north": (_LAB, [(0, [NORTH], "")]),
    "lab_west": (_LAB, [(0, [WEST], "")]),
    "dat_west": (_DAT, [(0, [WEST], "")]),
    "dat_north": (_DAT, [(0, [NORTH], "")]),
    "lab_east_west": (_LAB, [(0, [EAST, WEST], "")]),
}
# case: (its area, the cache drops missing items)
CASES: dict[str, tuple[str, bool]] = {
    **{name: (name, True) for name in _AREAS},
    "lab_west_kept": ("lab_west", False),
    "dat_north_kept": ("dat_north", False),
}


def _base(case: str) -> bytes:
    name, drops = CASES[case]
    return pivot_formats.template("compact", [("red", _AREAS[name])], {}, miss0=drops)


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
    return {
        case: [
            {"op": "copy_range", "range": f"Next!{pivot_formats.REF}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
        for case in CASES
    }


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose pivot table has a pivot format naming an item, copy "
        "a changed source over its data, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_missing_formats.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_missing_formats.py from a table Excel built), copies Next over Data,",
        "  refreshes the pivot table (copy_range, refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_missing_formats.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_missing_formats.tsv``."""
    method = (
        "each case's base (written by capture/pivot_missing_formats.py into a pivot table Excel "
        "built) opened, the changed source copied over the pivot's source and the pivot table "
        "refreshed through AppleScript (copy range, refresh table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_missing_formats.py", list(CASES),
                                      _base, lambda _: pivot_formats.REF, method,
                                      records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
