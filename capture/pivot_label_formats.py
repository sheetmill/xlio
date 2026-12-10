"""What Excel writes refreshing pivot tables with dates and numbers on the columns and the pages.

    uv run python -m capture.pivot_label_formats write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_label_formats read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_label_formats mac                      # <suite>.tsv

Each case's base is a table ``xlio.edit.Sheet.add_pivot_table`` wrote
(``tests/files/pivot_label_formats``: Date, Num, Region and Amount), its Date or Num field's number
format changed in file form (``FORMATS``), a page shown chosen. Then the table is refreshed: on
Windows by the job's ``refresh_pivot``, on the Mac through AppleScript. Recorded per case: the
pivot parts and the ``Pivot`` sheet's cells, as ``capture/pivot_refresh.py`` records them.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_refresh, pivot_totals

SUITE = "pivot_label_formats"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
_TABLE = "xl/pivotTables/pivotTable1.xml"
# a field's number format: as the base has it, none, percent, two decimals, d-mmm-yy
FORMATS = {"own": None, "none": "", "percent": "10", "decimals": "2", "month": "15"}
# case: (the base, the field, its format, the page's item)
CASES: dict[str, tuple[str, int, str, int | None]] = {
    "date_columns": ("date_columns", 0, "own", None),
    "date_columns_none": ("date_columns", 0, "none", None),
    "date_columns_month": ("date_columns", 0, "month", None),
    "number_columns": ("number_columns", 1, "own", None),
    "number_columns_percent": ("number_columns", 1, "percent", None),
    "date_number_columns": ("date_number_columns", 0, "own", None),
    "date_number_columns_none": ("date_number_columns", 0, "none", None),
    "date_number_columns_decimals": ("date_number_columns", 1, "decimals", None),
    "number_region_columns": ("number_region_columns", 1, "own", None),
    "number_region_columns_decimals": ("number_region_columns", 1, "decimals", None),
    "two_values": ("two_values", 0, "own", None),
    "two_values_none": ("two_values", 0, "none", None),
    "two_values_first": ("two_values_first", 0, "own", None),
    "date_page": ("date_page", 0, "own", 3),
    "date_page_none": ("date_page", 0, "none", 3),
    "date_page_all": ("date_page", 0, "own", None),
    "number_page": ("number_page", 1, "own", 3),
    "number_page_percent": ("number_page", 1, "percent", 3),
    "tabular": ("tabular", 0, "own", None),
    "tabular_decimals": ("tabular", 1, "decimals", None),
}


def _changed(xml: str, at: int, code: str | None, page: int | None) -> str:
    if page is not None:
        xml = re.sub(r'(<pageField fld="\d+")', rf'\1 item="{page}"', xml, count=1)
    if code is None:
        return xml
    m = list(re.finditer(r"<pivotField\b[^>]*>", xml))[at]
    head = re.sub(r'\snumFmtId="\d+"', "", m[0])
    if code:
        head = head.replace(" showAll=", f' numFmtId="{code}" showAll=', 1)
    return xml[: m.start()] + head + xml[m.end() :]


def _base(case: str) -> bytes:
    name, at, form, page = CASES[case]
    out = io.BytesIO()
    with zipfile.ZipFile(FILES / f"{name}.xlsx") as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename == _TABLE:
                body = _changed(body.decode("utf-8"), at, FORMATS[form], page).encode("utf-8")
            dst.writestr(info, body)
    return out.getvalue()


def records(data: bytes) -> list[list[str]]:
    return pivot_refresh.records(data)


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
        f"{SUITE}: open a workbook whose pivot table has dates or numbers on its columns or pages, "
        "refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_label_formats.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_label_formats.py from a table xlio wrote), refreshes the pivot table",
        "  (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_label_formats.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_label_formats.tsv``."""
    method = (
        "each case's base (written by capture/pivot_label_formats.py from a table xlio "
        "wrote) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(
        SUITE, "capture/pivot_label_formats.py", list(CASES), _base, lambda _: None, method,
        records, table='"PT"',
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
