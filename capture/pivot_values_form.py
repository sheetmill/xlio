"""What decides the form of the values field on the rows: the table's ``outline`` and ``compact``
or its ``outlineData`` and ``compactData``.

    uv run python -m capture.pivot_values_form write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_values_form read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_values_form mac                      # <suite>.tsv

Each case's base is the table of ``tests/files/pivot_options/rc.xlsx`` (Region and Product on the
rows, Year on the columns, Sum and Count of Amount) with its values field first or between on the
rows, its fields in compact, outline or tabular form, and the table's flags as the case says, one
of a pair without the other. Opened, its pivot table refreshed (on Windows by the job's
``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case: the
pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them, each cell's
format resolved (``capture.pivot_formats``).
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_formats, pivot_options, pivot_refresh, pivot_totals
from capture.pivot_formats_rows import FORMS

SUITE = "pivot_values_form"
_FLAGS = {  # the table's attributes
    "outline": ' outline="1"',
    "data": ' outlineData="1"',
    "both": ' outline="1" outlineData="1"',
    "loose": ' compact="0" outline="1"',
    "loose_data": ' outline="1" outlineData="1" compactData="0"',
    "closed": ' compact="0" outline="1" outlineData="1" compactData="0"',
    "closed_data": ' compact="0" outlineData="1" compactData="0"',
    "closed_outline": ' compact="0" outline="1" compactData="0"',
}
# case: (the fields' form, the table's flags, the values field's position)
CASES: dict[str, tuple[str, str, int]] = {
    f"{form}_{flags}_{place}": (form, flags, at)
    for form in ("compact", "outline", "tabular")
    for flags in _FLAGS
    for place, at in (("first", 0), ("between", 1))
}


def _base(case: str) -> bytes:
    form, flags, position = CASES[case]
    out = io.BytesIO()
    with zipfile.ZipFile(pivot_options.FILES / "rc.xlsx") as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                xml = pivot_options.patch(body.decode("utf-8"), [("values_at", "rows", position)])
                xml = re.sub(r'(\sindent="\d+")', rf"\1{_FLAGS[flags]}", xml, count=1)
                xml = re.sub(r"<pivotField\b((?:\s+(?:axis|dataField)=\"[^\"]*\")*)",
                             rf"<pivotField\1{FORMS[form][1]}", xml)  # fmt: skip
                body = xml.encode("utf-8")
            dst.writestr(info, body)
    return out.getvalue()


def records(data: bytes) -> list[list[str]]:
    parts = [r for r in pivot_refresh.records(data) if r[0] != "cell"]
    return parts + pivot_formats.records(data)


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
        f"{SUITE}: open a workbook whose pivot table has its values field "
        "on the rows and its own form flags apart, "
        "refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_values_form.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_values_form.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_values_form.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_values_form.tsv``."""
    method = (
        "each case's base (written by capture/pivot_values_form.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_values_form.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
