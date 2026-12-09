"""What Excel writes refreshing pivot tables whose values field comes before their column field.

    uv run python -m capture.pivot_values_first write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_values_first read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_values_first mac                      # <suite>.tsv

Each case's base is a table Excel for Windows built in capture ``pivot_combos``
(``tests/files/pivot_combos/<build>.before.xlsx``: ``values_col``, Region on the rows, Channel on
the columns, the sum and the count of Amount; ``nest_col_values``, Region and Product on the
rows), with the values field moved before Channel among the column fields, as Excel's field list
writes it (``colFields``, the column lines one until the refresh), compact or in tabular form (as
``capture/pivot_tabular.py`` writes it). Each case is opened, ``Next`` copied over ``Data`` and the
table refreshed: on Windows by the job's ``copy_range`` and ``refresh_pivot``, operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript (copy range, refresh table), and an ``.xlsx`` copy saved. Recorded
per case: the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records
them, and each cell's format resolved (``capture.pivot_formats.records``).
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import (
    apply_job,
    cli,
    pivot_combos,
    pivot_formats,
    pivot_refresh,
    pivot_tabular,
    pivot_totals,
)

SUITE = "pivot_values_first"
REF = pivot_combos.REF
# case: (its build, tabular)
CASES: dict[str, tuple[str, bool]] = {
    "first": ("values_col", False),
    "first_tab": ("values_col", True),
    "first_nest": ("nest_col_values", False),
    "first_nest_tab": ("nest_col_values", True),
}


def _first(data: bytes) -> bytes:
    """The values field moved before the column field (one column line until the refresh)."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                before = rb'<colFields count="2"><field x="(\d+)"/><field x="-2"/>'
                after = rb'<colFields count="2"><field x="-2"/><field x="\1"/>'
                part, n = re.subn(before, after, part)
                assert n == 1
                one = b'<colItems count="1"><i/></colItems>'
                part, n = re.subn(rb"<colItems\b.*?</colItems>", one, part, flags=re.S)
                assert n == 1
            dst.writestr(info, part)
    return out.getvalue()


def _base(case: str) -> bytes:
    build, tabular = CASES[case]
    data = _first((pivot_combos.FILES / f"{build}.before.xlsx").read_bytes())
    return pivot_tabular.tabular(data) if tabular else data


def records(data: bytes) -> list[list[str]]:
    """The pivot parts and cells (``capture/pivot_refresh.py``), and the cells resolved."""
    return pivot_refresh.records(data) + pivot_formats.records(data)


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
            {"op": "copy_range", "range": f"Next!{REF}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
        for case in CASES
    }


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose pivot table has its values field before its column "
        "field, copy a changed source over the pivot's source, refresh the pivot table and save "
        "an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_values_first.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_values_first.py from a table Excel built), copies a changed source over",
        "  the pivot's source, refreshes the pivot table (copy_range, refresh_pivot) and saves an",
        "  .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_values_first.py", method, job, result, _steps(),
                          records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_values_first.tsv``."""
    method = (
        "each case's base (written by capture/pivot_values_first.py from a table Excel for "
        "Windows built) opened, the changed source copied over the pivot's source and the pivot "
        "table refreshed through AppleScript (copy range, refresh table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_values_first.py", list(CASES), _base,
                                      lambda _: REF, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
