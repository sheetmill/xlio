"""What Excel writes refreshing pivot tables in tabular form whose fields are subtotaled by
functions.

    uv run python -m capture.pivot_tabular_functions write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_tabular_functions read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_tabular_functions mac                      # <suite>.tsv

Each case's base is a table of capture ``pivot_options`` (``tests/files/pivot_options/``: ``r1``,
Region and Product on the rows, Year on the columns, Sum of Amount; ``rc``, the same with Count of
Amount beside it) in tabular form (as ``capture/pivot_tabular.py`` writes it), its fields'
subtotals by one function or several (as ``capture/pivot_options.py`` writes them). Each case is
opened, its pivot table refreshed (on Windows by the job's ``refresh_pivot``, an operation listed
at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case:
the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them, and
each cell's format resolved (``capture.pivot_formats.records``).
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_options, pivot_tabular, pivot_totals

SUITE = "pivot_tabular_functions"
# case: (its pivot_options base, the changes)
CASES: dict[str, tuple[str, list[tuple[Any, ...]]]] = {
    "tab_sum": ("r1", [("subtotals", "Region", ["sum"])]),
    "tab_sum_two_data": ("rc", [("subtotals", "Region", ["sum"])]),
    "tab_max": ("r1", [("subtotals", "Region", ["max"])]),
    "tab_two": ("r1", [("subtotals", "Region", ["sum", "max"])]),
    "tab_inner": ("r1", [("subtotals", "Product", ["sum"])]),
    "tab_inner_two": ("r1", [("subtotals", "Product", ["min", "max"])]),
}


def _base(case: str) -> bytes:
    base, changes = CASES[case]
    out = io.BytesIO()
    path = pivot_options.FILES / f"{base}.xlsx"
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                body = pivot_options.patch(body.decode("utf-8"), changes).encode("utf-8")
            dst.writestr(info, body)
    return pivot_tabular.tabular(out.getvalue())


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
        f"{SUITE}: open a workbook whose pivot table, in tabular form, subtotals fields by "
        "functions, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_tabular_functions.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_tabular_functions.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_tabular_functions.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_tabular_functions.tsv``."""
    method = (
        "each case's base (written by capture/pivot_tabular_functions.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_tabular_functions.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
