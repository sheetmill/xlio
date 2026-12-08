"""What Excel writes refreshing a pivot table whose source is a table or a defined name.

    uv run python -m capture.pivot_source write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_source read JOB_DIR RESULT_DIR  # windows/pivot_source.tsv
    uv run python -m capture.pivot_source mac                      # pivot_source.tsv

Each case's base is the table Excel built in capture ``pivot_refresh``, case ``basic``
(``tests/files/pivot_refresh/basic.before.xlsx``), with its source range ``Data!A1:D9`` made a
table ``Sales`` (case ``table``, by ``xlio.edit.Sheet.add_table``) or a defined name ``Src``
(case ``name``, ``xlio.edit.Workbook.set_name``), and the cache's source that table or name
(``<worksheetSource name="..."/>``, as Excel writes a source given by name). Then ``Next`` is
copied over ``Data`` and the table refreshed, as in ``capture/pivot_totals.py``: on Windows by
the job's ``copy_range`` and ``refresh_pivot``, operations listed at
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

SUITE = "pivot_source"
FILES = pivot_refresh.FILES
CASES = {"table": "Sales", "name": "Src"}
REF = pivot_refresh._ref(pivot_refresh.BASIC)


def _base(case: str) -> bytes:
    import xlio.edit

    out = io.BytesIO()
    with xlio.edit.open(FILES / "basic.before.xlsx") as package:
        if case == "table":
            from xlio.edit import TableColumn

            names = ("Region", "Product", "Amount", "Units")
            columns = [TableColumn(k + 1, n) for k, n in enumerate(names)]
            package.sheet("Data").add_table(1, 1, 9, 4, columns=columns, name=CASES[case])
        else:
            package.book.set_name(CASES[case], "Data!$A$1:$D$9")
        package.save_to(out)
    named = io.BytesIO()
    with zipfile.ZipFile(out) as src, zipfile.ZipFile(named, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", info.filename):
                named_source = b'<worksheetSource name="%s"/>' % CASES[case].encode()
                part, n = re.subn(rb"<worksheetSource\b[^>]*/>", named_source, part)
                assert n == 1
            dst.writestr(info, part)
    return named.getvalue()


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"pivot_source_{case}.xlsx"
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
        f"{SUITE}: open a workbook, copy a changed source over a pivot table's source, a table "
        "or a defined name, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_source.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_source.py), copies a changed source over the pivot's source,",
        "  refreshes the pivot table (copy_range, refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_source.py", method, job, result, _steps(),
                          pivot_refresh.records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_source.tsv``."""
    method = (
        "each case's base (a copy kept from capture pivot_refresh's Windows job, its pivot "
        "table's source made a table or a defined name) opened, the changed source copied over "
        "the pivot's source and the pivot table refreshed through AppleScript (copy range, "
        "refresh table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_source.py", list(CASES), _base,
                                      lambda _: REF, method)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
