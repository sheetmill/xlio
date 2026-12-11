"""The column widths Excel fits to pivot tables of other styles, longer labels and forms.

    uv run python -m capture.pivot_fit write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_fit read JOB_DIR RESULT_DIR  # windows/pivot_fit.tsv
    uv run python -m capture.pivot_fit mac                      # pivot_fit.tsv

With "autofit columns on update" on, Excel fits a pivot table's columns to its own cells when it
builds or refreshes it (capture ``pivot_widths``). Each refresh case's base is the table Excel
built in capture ``pivot_refresh``, case ``basic`` (``tests/files/pivot_refresh/basic.before.xlsx``,
``PivotStyleLight16``, compact), with longer labels on sheet ``Next`` and one change in its
definition: none; the style ``PivotStyleMedium9``, ``PivotStyleDark2`` or ``PivotStyleLight1``;
row and column headers off (``showRowHeaders``, ``showColHeaders``); tabular form (as
``capture/pivot_tabular.py`` writes it). ``Next`` is copied over ``Data`` and the table
refreshed: on Windows by the job's ``copy_range`` and ``refresh_pivot``, on the Mac through
AppleScript as in ``capture/pivot_totals.py``. Case ``build`` (Windows only: Excel for Mac's
AppleScript makes no pivot table) builds ``basic``'s table on the longer labels by the job's
``pivot_table``. Operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md.
Recorded per case: sheet ``Pivot``'s ``<cols>`` and the table's location, as
``capture/pivot_widths.py`` records them, and the table's style.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_refresh, pivot_tabular, pivot_totals, pivot_widths

SUITE = "pivot_fit"
FILES = pivot_refresh.FILES
REF = pivot_refresh._ref(pivot_refresh.BASIC)
_LONG = {"East": "Eastern seaboard region", "West": "Western mountain region",
         "Apple": "Apple (Granny Smith)", "Cherry": "Cherry, sour"}  # fmt: skip
LONG = [[_LONG.get(v, v) if isinstance(v, str) else v for v in row]
        for row in pivot_refresh.BASIC_AFTER]  # fmt: skip
# refresh case: (the definition's attribute changes on pivotTableStyleInfo, or "tabular")
REFRESHES: dict[str, str | None] = {
    "long": None,
    "medium9": 'name="PivotStyleMedium9"',
    "dark2": 'name="PivotStyleDark2"',
    "light1": 'name="PivotStyleLight1"',
    "headers_off": 'showRowHeaders="0" showColHeaders="0"',
    "tabular": "tabular",
}
CASES = (*REFRESHES, "build")


def _changed(data: bytes, change: str | None) -> bytes:
    if change == "tabular":
        return pivot_tabular.tabular(data)
    if change is None:
        return data
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                for attr in re.findall(r'(\w+)="[^"]*"', change):
                    value = re.search(rf'{attr}="([^"]*)"', change)
                    assert value is not None
                    pattern = rb"(<pivotTableStyleInfo\b[^>]*?\s" + attr.encode() + rb')="[^"]*"'
                    new = rb'\1="' + value[1].encode() + b'"'
                    part, n = re.subn(pattern, new, part)
                    assert n == 1
            dst.writestr(info, part)
    return out.getvalue()


def _base(case: str) -> bytes:
    """A refresh case's base: ``basic``'s table changed, the longer labels on ``Next``."""
    import xlio.edit

    out = io.BytesIO()
    data = _changed((FILES / "basic.before.xlsx").read_bytes(), REFRESHES[case])
    with xlio.edit.open(io.BytesIO(data)) as package:
        nxt = package.sheet("Next")
        for r, row in enumerate(LONG, start=1):
            for c, value in enumerate(row, start=1):
                nxt.set(r, c, value)
        package.save_to(out)
    return out.getvalue()


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in REFRESHES:
        out[case] = folder / f"pivot_fit_{case}.xlsx"
        out[case].write_bytes(_base(case))
    out["build"] = folder / "pivot_fit_build.xlsx"
    pivot_refresh._book(out["build"], {**pivot_refresh.CASES["basic"], "before": LONG})
    return out


def records(data: bytes) -> list[list[str]]:
    """The columns, the table's location and its style."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        tables = [n for n in z.namelist() if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", n)]
        style = re.search(r"<pivotTableStyleInfo\b[^>]*>", z.read(tables[0]).decode())
    return [*pivot_widths.records(data), ["style", "", style[0] if style else "none"]]


def _steps() -> dict[str, list[dict[str, object]]]:
    refresh: list[dict[str, object]] = [
        {"op": "copy_range", "range": f"Next!{REF}", "destination": "Data!A1"},
        {"op": "refresh_pivot", "pivot": "PT"},
    ]
    spec = pivot_refresh.CASES["basic"]
    build = {"op": "pivot_table", "source": f"Data!{REF}", "destination": "Pivot!A3", "name": "PT",
             "rows": spec["rows"], "columns": spec["cols"],
             "values": [{"field": f, "function": fn} for f, fn in spec["values"]]}  # fmt: skip
    return {**dict.fromkeys(REFRESHES, refresh), "build": [build]}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, copy a changed source over a pivot table's source and "
        "refresh it, or build a pivot table, and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_fit.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_fit.py), copies a changed source over the pivot's source and",
        "  refreshes it (copy_range, refresh_pivot) or builds a pivot table (pivot_table),",
        "  and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_fit.py", method, job, result, _steps(), records)


def mac() -> Path:
    """The Mac capture of the refreshes: ``tests/captures/pivot_fit.tsv``."""
    method = (
        "each refresh case's base (the copy kept from capture pivot_refresh's Windows job, its "
        "pivot table's style, headers or form changed, longer labels on Next) opened, the "
        "changed source copied over the pivot's source and the pivot table refreshed through "
        "AppleScript (copy range, refresh table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_fit.py", list(REFRESHES), _base,
                                      lambda _: REF, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
