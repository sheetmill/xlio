"""What Excel writes refreshing pivot tables with merged item labels beside two data fields among
the column fields, beside page fields, and beside pivot formats.

    uv run python -m capture.pivot_merge_more write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_merge_more read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_merge_more mac                      # <suite>.tsv

Bases: the tables of capture ``pivot_values_first`` (the values field before the column field,
compact or tabular, as ``capture/pivot_values_first.py`` writes them), table ``rc`` of capture
``pivot_options`` (``tests/files/pivot_options/``: the values field after the column field), in
tabular form where the case says so (as ``capture/pivot_tabular.py`` writes it), and table ``r1``
with Year on the page axis (as ``capture/pivot_values_rows.py`` moves it). Each gets "Merge and
center cells with labels" (``mergeItem="1"``), and where the case says so a format (a fill) as
``capture/pivot_formats.py`` writes its templates. Each case is opened, its pivot table refreshed
(on Windows by the job's ``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case:
as ``capture/pivot_layout_options.py`` records them, merged ranges included.
"""

from __future__ import annotations

import io
import re
import tempfile
import zipfile
from pathlib import Path
from typing import Any

from capture import (
    apply_job,
    cli,
    pivot_formats,
    pivot_layout_options,
    pivot_options,
    pivot_tabular,
    pivot_totals,
    pivot_values_first,
    pivot_values_rows,
)

SUITE = "pivot_merge_more"
_LAB = 'dataOnly="0" labelOnly="1" fieldPosition="0"'
_DAT = 'collapsedLevelsAreSubtotals="1" fieldPosition="0"'
# case: (base, tabular, a format or None)
CASES: dict[str, tuple[str, bool, Any]] = {
    "first_tab": ("first_tab", True, None),
    "first_cmp": ("first", False, None),
    "rc_tab": ("rc", True, None),
    "rc_cmp": ("rc", False, None),
    "page_tab": ("page", True, None),
    "first_tab_lab": ("first_tab", True, (_LAB, [(0, [0], "")])),
    "rc_tab_dat": ("rc", True, ('outline="0" ' + _DAT, [])),
}


def _merged(data: bytes) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                part, n = re.subn(rb' name="PT"', rb' mergeItem="1" name="PT"', part, count=1)
                assert n == 1
            dst.writestr(info, part)
    return out.getvalue()


def _page(data: bytes) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                part = pivot_values_rows._to_page(part.decode(), 2).encode()
            dst.writestr(info, part)
    return out.getvalue()


def _base(case: str) -> bytes:
    base, tabular, area = CASES[case]
    if base.startswith("first"):
        data = pivot_values_first._base(base)
    elif base == "rc":
        data = (pivot_options.FILES / "rc.xlsx").read_bytes()
    else:
        data = _page((pivot_options.FILES / "r1.xlsx").read_bytes())
    if tabular and not base.startswith("first"):
        data = pivot_tabular.tabular(data)
    if area is not None:
        with tempfile.TemporaryDirectory() as folder:
            path = Path(folder) / "base.xlsx"
            path.write_bytes(data)
            data = pivot_formats.template("compact", [("red", area)], {}, base=path)
    return _merged(data)


def records(data: bytes) -> list[list[str]]:
    return pivot_layout_options.records(data)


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
        f"{SUITE}: open a workbook whose pivot table merges its item labels, refresh the pivot "
        "table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_merge_more.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_merge_more.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_merge_more.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_merge_more.tsv``."""
    method = (
        "each case's base (written by capture/pivot_merge_more.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_merge_more.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
