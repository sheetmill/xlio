"""What Excel writes refreshing pivot tables without row fields, or with the values on the rows.

    uv run python -m capture.pivot_layouts build-write JOB_ID OUT_DIR     # the building job
    uv run python -m capture.pivot_layouts build-read JOB_DIR RESULT_DIR  # windows/<build>.tsv
    uv run python -m capture.pivot_layouts write JOB_ID OUT_DIR           # the refreshing job
    uv run python -m capture.pivot_layouts read JOB_DIR RESULT_DIR        # windows/<suite>.tsv
    uv run python -m capture.pivot_layouts mac                            # <suite>.tsv

Each built base (sheet ``Data``: Region, Product, Channel, Amount, as capture ``pivot_combos``
writes it; ``Next``: the changed source) is made by Excel for Windows: the building job's
``pivot_table`` makes ``PT`` at ``Pivot!A3`` (:data:`BUILDS`: Region on the rows and Channel on the
columns; Region, or Region and Product, on the rows with the sum and the count of Amount) and saves
a copy (kept stripped as ``tests/files/pivot_layouts/<build>.built.xlsx``); then ``Next`` is copied
over ``Data``, the table refreshed and a copy saved, recorded as the building capture. Each case of
:data:`CASES` is a kept copy as built, or changed as Excel's own settings write it: the build
``columns`` with Region taken off the rows, tabular form (as ``capture/pivot_tabular.py`` writes
it), the values field moved from the columns to the rows after the row fields (Excel's Values on
the rows), and format records (as ``capture/pivot_formats.py`` writes its templates) on the values
field's labels and cells. The refreshing job opens each case, copies ``Next`` over ``Data``,
refreshes ``PT`` and saves a copy, operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md;
on the Mac the same through AppleScript. Recorded per case: the pivot parts and sheet ``Pivot``'s
cells, as ``capture/pivot_refresh.py`` records them, and each cell's format resolved
(``capture.pivot_formats.records``).
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path
from typing import Any

from capture import (
    apply_job,
    cli,
    pivot_combos,
    pivot_formats,
    pivot_refresh,
    pivot_tabular,
    pivot_totals,
)
from capture.fixtures import strip
from capture.pivot_load import anonymous

SUITE = "pivot_layouts"
BUILD = "pivot_layouts_build"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / "pivot_layouts"
REF = pivot_combos.REF
TWO = [("Amount", "sum"), ("Amount", "count")]
BUILDS: dict[str, dict[str, Any]] = {
    "columns": {"rows": ["Region"], "cols": ["Channel"], "values": TWO[:1]},
    "values": {"rows": ["Region"], "cols": [], "values": TWO},
    "values_nest": {"rows": ["Region", "Product"], "cols": [], "values": TWO},
}
_LAB = pivot_formats._LAB
_DAT = pivot_formats._DAT
_V = 4294967294  # the values field
# case: (its build, tabular, values on the rows, format records); a build named columns
# loses its row field (Region taken off the rows)
CASES: dict[str, tuple[str, bool, bool, list[tuple[str, Any]]]] = {
    "columns": ("columns", False, False, []),
    "columns_tab": ("columns", True, False, []),
    "rows_values": ("values", False, True, []),
    "rows_values_tab": ("values", True, True, []),
    "rows_values_nest_tab": ("values_nest", True, True, []),
    "fmt_caption": ("values", True, True, [("red", (_LAB, [(_V, [1], "")]))]),
    "fmt_values": ("values", True, True, [("red", (_DAT, [(_V, [1], "")]))]),
    "fmt_item_values": ("values", True, True,
                        [("red", (_DAT, [(0, [0], 'selected="0"'), (_V, [0], "")]))]),
    "fmt_label": ("values", True, True, [("red", (_LAB, [(0, [1], "")]))]),
    "fmt_grand": ("values", True, True, [("red", ('dataOnly="0" grandRow="1" outline="0" '
                                                  'fieldPosition="0"', []))]),
    "fmt_all": ("values", True, True, [("red", ('type="all" dataOnly="0" outline="0" '
                                                'fieldPosition="0"', []))]),
}  # fmt: skip


def _build_bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for name in BUILDS:
        out[name] = folder / f"{BUILD}_{name}.xlsx"
        source = {"before": pivot_combos.COMBO, "after": pivot_combos.COMBO_AFTER, "cells": {}}
        pivot_refresh._book(out[name], source)
    return out


def _build_steps() -> dict[str, list[dict[str, object]]]:
    out: dict[str, list[dict[str, object]]] = {}
    for k, (name, b) in enumerate(BUILDS.items()):
        build: dict[str, object] = {
            "op": "pivot_table", "source": f"Data!{REF}", "destination": "Pivot!A3",
            "name": "PT", "rows": b["rows"],
            "values": [{"field": f, "function": fn} for f, fn in b["values"]],
        }  # fmt: skip
        if b["cols"]:
            build["columns"] = b["cols"]
        out[name] = [
            build,
            {"op": "save_as", "name": f"case{k:02d}.before.xlsx", "format": "xlsx"},
            {"op": "copy_range", "range": f"Next!{REF}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
    return out


def build_write(job_id: str, out: Path) -> Path:
    """The building job's folder."""
    purpose = (
        f"{BUILD}: open a workbook, build a pivot table and save a copy, copy a changed source "
        "over the pivot's source, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _build_steps(), _build_bases(out / "bases"))


def build_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_layouts_build.tsv``, its job, and the kept builds."""
    FILES.mkdir(parents=True, exist_ok=True)
    for k, name in enumerate(BUILDS):
        path = result / "artifacts" / f"case{k:02d}.before.xlsx"
        if path.exists():
            (FILES / f"{name}.built.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_layouts.py), builds the pivot table, saves a copy (kept stripped as",
        "  tests/files/pivot_layouts/<case>.built.xlsx), copies the changed source over the",
        "  pivot's source, refreshes the pivot table and saves an .xlsx copy",
    ]
    return apply_job.read(BUILD, "capture/pivot_layouts.py", method, job, result,
                          _build_steps(), pivot_refresh.records)  # fmt: skip


def _values_on_rows(data: bytes) -> bytes:
    """The values field moved from the columns to the rows, after the row fields."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                part, n = re.subn(rb'<colFields count="1"><field x="-2"/></colFields>', b"", part)
                assert n == 1
                rows = re.search(rb'<rowFields count="(\d+)">(.*?)</rowFields>', part)
                assert rows is not None
                more = b'<rowFields count="%d">%s<field x="-2"/></rowFields>' % (
                    int(rows[1]) + 1,
                    rows[2],
                )
                part = part[: rows.start()] + more + part[rows.end() :]
                if b"dataOnRows" not in part:
                    part = part.replace(b' dataCaption="', b' dataOnRows="1" dataCaption="', 1)
            dst.writestr(info, part)
    return out.getvalue()


def _no_rows(data: bytes) -> bytes:
    """The row field taken off the rows, as the field list's unticking writes it: no
    ``rowFields``, the field off the axis, one grand line."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                part, n = re.subn(rb"<rowFields\b.*?</rowFields>", b"", part, flags=re.S)
                assert n == 1
                part, n = re.subn(rb'<pivotField axis="axisRow"', b"<pivotField", part)
                assert n == 1
                one = b'<rowItems count="1"><i/></rowItems>'
                part, n = re.subn(rb"<rowItems\b.*?</rowItems>", one, part, flags=re.S)
                assert n == 1
            dst.writestr(info, part)
    return out.getvalue()


def _base(case: str) -> bytes:
    build, tabular, on_rows, formats = CASES[case]
    data = (FILES / f"{build}.built.xlsx").read_bytes()
    if build == "columns":
        data = _no_rows(data)
    if on_rows:
        data = _values_on_rows(data)
    if tabular:
        data = pivot_tabular.tabular(data)
    if formats:
        path = FILES / f"{case}.tmp.xlsx"
        try:
            path.write_bytes(data)
            data = pivot_formats.template("compact", formats, {}, base=path)
        finally:
            path.unlink(missing_ok=True)
    return data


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
    """The refreshing job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose pivot table has no row fields or its values on the "
        "rows, copy a changed source over the pivot's source, refresh the pivot table and save "
        "an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_layouts.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_layouts.py from a table Excel built), copies a changed source over the",
        "  pivot's source, refreshes the pivot table (copy_range, refresh_pivot) and saves an",
        "  .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_layouts.py", method, job, result, _steps(),
                          records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_layouts.tsv``."""
    method = (
        "each case's base (written by capture/pivot_layouts.py from a table Excel for Windows "
        "built) opened, the changed source copied over the pivot's source and the pivot table "
        "refreshed through AppleScript (copy range, refresh table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_layouts.py", list(CASES), _base,
                                      lambda _: REF, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "build-write": (build_write, ["job_id", "out:path"], "write the building job's folder"),
        "build-read": (build_read, ["job:path", "result:path"], "read the building job's result"),
        "write": (windows_write, ["job_id", "out:path"], "write the refreshing job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the refreshing job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
