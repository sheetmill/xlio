"""Which cells Excel measures when it fits a pivot table's columns, on a build and a refresh.

    uv run python -m capture.pivot_widths write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_widths read JOB_DIR RESULT_DIR  # windows/pivot_widths.tsv
    uv run python -m capture.pivot_widths mac                      # pivot_widths.tsv

With "autofit columns on update" on (``useAutoFormatting``), Excel fits the columns of a pivot
table it builds or refreshes. Cases: ``build_above`` builds ``capture/pivot_refresh.py``'s
``basic`` table at ``Pivot!A3`` under a long text in ``B1`` (a value above the table leaves
fitting on: capture ``pivot_build``); ``refresh_above`` refreshes the table Excel built there
(``tests/files/pivot_refresh/basic.before.xlsx``) with a long text put in ``A1``;
``refresh_narrower`` refreshes it after its source loses two of its three products, so the table
covers two columns fewer. On Windows the job's ``pivot_table`` builds, or ``copy_range`` and
``refresh_pivot`` refresh, and an ``.xlsx`` copy is saved, operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md;
on the Mac (refreshes only) through AppleScript as in ``capture/pivot_totals.py``. Recorded per
case: sheet ``Pivot``'s ``<cols>`` and the table's location.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_refresh, pivot_totals

SUITE = "pivot_widths"
FILES = pivot_refresh.FILES
LONG = "a text far wider than any of the pivot table's own cells"
REF = pivot_refresh._ref(pivot_refresh.BASIC)
NARROW = [pivot_refresh.H] + [[r[0], "Apple", r[2], r[3]] for r in pivot_refresh.BASIC[1:]]
CASES = ("build_above", "refresh_above", "refresh_narrower")


def _template(case: str) -> bytes:
    import xlio.edit

    out = io.BytesIO()
    with xlio.edit.open(FILES / "basic.before.xlsx") as package:
        if case == "refresh_above":
            package.sheet("Pivot").set(1, 1, LONG)
        else:
            nxt = package.sheet("Next")
            for r, row in enumerate(NARROW, start=1):
                for c, value in enumerate(row, start=1):
                    nxt.set(r, c, value)
        package.save_to(out)
    return out.getvalue()


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {case: folder / f"pivot_widths_{case}.xlsx" for case in CASES}
    pivot_refresh._book(out["build_above"], {**pivot_refresh.CASES["basic"], "cells": {"B1": LONG}})
    for case in CASES[1:]:
        out[case].write_bytes(_template(case))
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    spec = pivot_refresh.CASES["basic"]
    build = {"op": "pivot_table", "source": f"Data!{REF}", "destination": "Pivot!A3", "name": "PT",
             "rows": spec["rows"], "columns": spec["cols"],
             "values": [{"field": f, "function": fn} for f, fn in spec["values"]]}  # fmt: skip
    refresh: list[dict[str, object]] = [
        {"op": "copy_range", "range": f"Next!{REF}", "destination": "Data!A1"},
        {"op": "refresh_pivot", "pivot": "PT"},
    ]
    return {"build_above": [build], "refresh_above": refresh, "refresh_narrower": refresh}


def records(data: bytes) -> list[list[str]]:
    """Sheet ``Pivot``'s columns and the pivot table's location."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        book = z.read("xl/workbook.xml").decode()
        rels = z.read("xl/_rels/workbook.xml.rels").decode()
        rid = re.search(r'<sheet name="Pivot"[^>]*r:id="([^"]+)"', book)
        assert rid is not None
        target = re.search(rf'<Relationship\b[^>]*Id="{rid[1]}"[^>]*>', rels)
        assert target is not None
        name = re.search(r'Target="([^"]+)"', target[0])
        assert name is not None
        sheet = z.read("xl/" + name[1].removeprefix("/xl/")).decode()
        tables = [n for n in z.namelist() if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", n)]
        location = re.search(r"<location\b[^>]*>", z.read(tables[0]).decode()) if tables else None
    out = [["location", "", location[0] if location else "none"]]
    out += [["col", m[1], m[0]] for m in re.finditer(r'<col min="(\d+)"[^>]*/>', sheet)]
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, build a pivot table, or copy a changed source over a pivot "
        "table's source and refresh it, and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_widths.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_widths.py), builds a pivot table (pivot_table) or copies a changed",
        "  source over the pivot's source and refreshes it (copy_range, refresh_pivot), and",
        "  saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_widths.py", method, job, result, _steps(), records)


def mac() -> Path:
    """The Mac capture of the refreshes: ``tests/captures/pivot_widths.tsv``."""
    method = (
        "each refresh case's base (the copy kept from capture pivot_refresh's Windows job, a long "
        "text above its pivot table or a narrower source on Next) opened, the changed source "
        "copied over the pivot's source and the pivot table refreshed through AppleScript (copy "
        "range, refresh table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_widths.py", list(CASES[1:]),
                                      _template, lambda _: REF, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
