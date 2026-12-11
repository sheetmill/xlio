"""What Excel writes refreshing a pivot table in tabular form.

    uv run python -m capture.pivot_tabular write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_tabular read JOB_DIR RESULT_DIR  # windows/pivot_tabular.tsv
    uv run python -m capture.pivot_tabular mac                      # pivot_tabular.tsv

Each case's base is a table Excel built in capture ``pivot_refresh`` or ``pivot_combos``
(``tests/files/<suite>/<case>.before.xlsx``) shown in tabular form, as Excel's Report Layout >
Show in Tabular Form writes it: ``compact="0" compactData="0"`` on the table, ``compact="0"
outline="0"`` on each field. Then ``Next`` is copied over ``Data`` and the table refreshed, as in
``capture/pivot_totals.py``: on Windows by the job's ``copy_range`` and ``refresh_pivot``,
operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript, and an ``.xlsx`` copy saved. Recorded per case: the pivot parts
and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_combos, pivot_refresh, pivot_totals

SUITE = "pivot_tabular"
# case: (the suite that built it, its case)
CASES = {
    "basic": (pivot_refresh, "basic"),
    "nest": (pivot_refresh, "nest"),
    "nestcol": (pivot_refresh, "nestcol"),
    "agg": (pivot_refresh, "agg"),
    "nest_col": (pivot_combos, "nest_col"),
    "nest_values": (pivot_combos, "nest_values"),
}


def tabular(data: bytes) -> bytes:
    """``data``'s pivot table in tabular form."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                part, n = re.subn(rb'(\sindent="\d+")', rb'\1 compact="0" compactData="0"', part,
                                  count=1)  # fmt: skip
                assert n == 1
                part = re.sub(rb"<pivotField\b((?:\s+(?:axis|dataField)=\"[^\"]*\")*)",
                              rb'<pivotField\1 compact="0" outline="0"', part)  # fmt: skip
            dst.writestr(info, part)
    return out.getvalue()


def _base(case: str) -> bytes:
    suite, name = CASES[case]
    return tabular((suite.FILES / f"{name}.before.xlsx").read_bytes())


def _ref(case: str) -> str:
    suite, name = CASES[case]
    return pivot_refresh._ref(suite.CASES[name]["before"])


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"pivot_tabular_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {
        case: [
            {"op": "copy_range", "range": f"Next!{_ref(case)}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
        for case in CASES
    }


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, copy a changed source over a pivot table's source, refresh "
        "the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_tabular.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_tabular.py), copies a changed source over the pivot's source,",
        "  refreshes the pivot table (copy_range, refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_tabular.py", method, job, result, _steps(),
                          pivot_refresh.records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_tabular.tsv``."""
    method = (
        "each case's base (a copy kept from capture pivot_refresh's or pivot_combos' Windows job, "
        "its pivot table in tabular form) opened, the changed source copied over the pivot's "
        "source and the pivot table refreshed through AppleScript (copy range, refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_tabular.py", list(CASES), _base, _ref,
                                      method)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
