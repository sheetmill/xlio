"""What Excel writes refreshing a pivot table with a sorted field or a data field's other function.

    uv run python -m capture.pivot_fields write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_fields read JOB_DIR RESULT_DIR  # windows/pivot_fields.tsv
    uv run python -m capture.pivot_fields mac                      # pivot_fields.tsv

Each case's base is a table Excel built in capture ``pivot_refresh``
(``tests/files/pivot_refresh/<base>.before.xlsx``) with one field changed in its definition, as
Excel's Sort and Value Field Settings write it: a row or column field sorted ascending or
descending by its items (``sortType``), or the data field summarized by ``average``, ``max`` or
``min`` (``subtotal``, its name ``Average of Amount``, ...). Then ``Next`` is copied over ``Data``
and the table refreshed, as in ``capture/pivot_totals.py``: on Windows by the job's
``copy_range`` and ``refresh_pivot``, operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript, and an ``.xlsx`` copy saved. Recorded per case: the pivot parts
and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_refresh, pivot_totals

SUITE = "pivot_fields"
FILES = pivot_refresh.FILES
# case: (pivot_refresh's case, the field (its index), the change)
CASES: dict[str, tuple[str, int, str]] = {
    "rows_descending": ("basic", 0, "descending"),
    "columns_descending": ("basic", 1, "descending"),
    "inner_ascending": ("nest", 1, "ascending"),
    "average": ("basic", 2, "average"),
    "max": ("basic", 2, "max"),
    "min": ("basic", 2, "min"),
}
_NAMES = {"average": "Average", "max": "Max", "min": "Min"}


def changed(case: str, data: bytes) -> bytes:
    """``data``'s pivot table with ``case``'s change."""
    _, index, change = CASES[case]
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                if change in _NAMES:
                    part, n = re.subn(
                        rb'<dataField name="Sum of ([^"]*)" fld="%d"' % index,
                        rb'<dataField name="%s of \1" fld="%d" subtotal="%s"'
                        % (_NAMES[change].encode(), index, change.encode()),
                        part,
                    )  # fmt: skip
                else:
                    fields = list(re.finditer(rb"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)",
                                              part, re.S))  # fmt: skip
                    m = fields[index]
                    sort = rb'\1 sortType="%s"' % change.encode()
                    element, n = re.subn(rb'(\sshowAll="0")', sort, m[0], count=1)
                    part = part[: m.start()] + element + part[m.end() :]
                assert n == 1
            dst.writestr(info, part)
    return out.getvalue()


def _base(case: str) -> bytes:
    return changed(case, (FILES / f"{CASES[case][0]}.before.xlsx").read_bytes())


def _ref(case: str) -> str:
    return pivot_refresh._ref(pivot_refresh.CASES[CASES[case][0]]["before"])


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"pivot_fields_{case}.xlsx"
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
    """``tests/captures/windows/pivot_fields.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_fields.py), copies a changed source over the pivot's source,",
        "  refreshes the pivot table (copy_range, refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_fields.py", method, job, result, _steps(),
                          pivot_refresh.records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_fields.tsv``."""
    method = (
        "each case's base (a copy kept from capture pivot_refresh's Windows job, a field of its "
        "pivot table sorted or its data field summarized otherwise) opened, the changed source "
        "copied over the pivot's source and the pivot table refreshed through AppleScript (copy "
        "range, refresh table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_fields.py", list(CASES), _base, _ref,
                                      method)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
