"""What Excel writes for slicers and timelines used on pivot tables, then refreshing them.

    uv run python -m capture.pivot_slicers write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_slicers read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_slicers mac                      # <suite>.tsv

Each base (written as ``capture/pivot_refresh.py`` writes its own) holds the source on sheet
``Data`` (Region, Product, Code, Date, Amount: text in two cases, a blank, numbers, dates, one
with a time) and the changed source on ``Next`` (a Region and a Product gone, one of each new, a
date before the others). On Windows the job's ``pivot_table`` builds ``PT`` at ``Pivot!A3``,
``slicer`` adds the case's slicers, ``timeline`` its timeline with the range chosen,
``slicer_select`` chooses items in a slicer, each through the object model as a click in the view
does; a copy is saved (kept stripped as ``tests/files/pivot_slicers/<case>.before.xlsx``),
``copy_range`` copies ``Next`` over ``Data``, ``refresh_pivot`` refreshes ``PT`` and an ``.xlsx``
copy is saved, operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md.
On the Mac each kept copy is refreshed through AppleScript as in ``capture/pivot_totals.py``.
Recorded per case: the pivot, slicer and timeline parts by name, and the cells of the sheets
whose names start with ``Pivot``.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_refresh, pivot_totals
from capture.clear_ops import _one_line
from capture.fixtures import strip
from capture.pivot_load import anonymous
from capture.pivot_refresh import D

SUITE = "pivot_slicers"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
BEFORE: list[list[Any]] = [
    ["Region", "Product", "Code", "Date", "Amount"],
    ["West", "pear", 10, D(2024, 3, 5), 11],
    ["East", "Apple", 3, D(2024, 1, 20), 12],
    ["North", "banana", 2, D(2024, 7, 1), 13],
    ["West", "Apple", 25, D(2025, 2, 14), 14],
    ["South", None, 3, D(2024, 11, 30), 15],
    ["East", "cherry", 10, D(2025, 6, 9), 16],
    ["North", "pear", 2, D(2024, 3, 5), 17],
    ["West", "banana", 3, D(2025, 9, 22), 18],
    ["South", "cherry", 10, D(2024, 1, 20), 19],
    ["East", "pear", 2, D(2025, 12, 31), 20],
    ["South", "Apple", 25, D(2024, 12, 31, 14, 30), 21],
]
AFTER = [r[:] for r in BEFORE]
for _row in AFTER[1:]:
    _row[0] = "Alpha" if _row[0] == "North" else _row[0]  # North gone, Alpha new
    _row[1] = "kiwi" if _row[1] == "banana" else _row[1]  # banana gone, kiwi new
AFTER[4][2] = AFTER[11][2] = 7  # 25 gone, 7 new
AFTER[1][3] = D(2023, 6, 15)
REF = pivot_refresh._ref(BEFORE)
_RANGE = ("2024-03-01", "2024-12-31")


def _slicer(field: str, sheet: str = "Pivot") -> dict[str, object]:
    return {"op": "slicer", "pivot": "PT", "field": field, "sheet": sheet}


def _select(field: str, *items: str, again: str = "") -> dict[str, object]:
    return {"op": "slicer_select", "cache": f"Slicer_{field}{again}", "selected": list(items)}


def _timeline(span: tuple[str, str] | None = _RANGE) -> dict[str, object]:
    step: dict[str, object] = {"op": "timeline", "pivot": "PT", "field": "Date", "sheet": "Pivot"}
    return {**step, "start": span[0], "end": span[1]} if span else step


_PAGE: dict[str, object] = {"op": "pivot_settings", "pivot": "PT", "settings": [
    {"field": "Product", "current_page": "pear"}]}  # fmt: skip
_COPY: dict[str, object] = {"op": "copy_sheet", "sheet": "Pivot", "after": "Pivot"}


def _case(*steps: dict[str, object], **axes: list[str]) -> dict[str, Any]:
    return {"rows": ["Region"], "columns": [], "filters": [], **axes, "steps": list(steps)}


# case: the table's axes, and what is done to it before it is kept
CASES: dict[str, dict[str, Any]] = {
    "all": _case(_slicer("Region")),
    "two_of_four": _case(_slicer("Region"), _select("Region", "East", "West")),
    "gone_selected": _case(_slicer("Region"), _select("Region", "North", "East")),
    "one": _case(_slicer("Region"), _select("Region", "South")),
    "cleared": _case(_slicer("Region"), _select("Region", "South"),
                     {"op": "slicer_select", "cache": "Slicer_Region", "clear": True}),
    "off_axis": _case(_slicer("Product"), _slicer("Code"), _slicer("Region"),
                      _select("Product", "cherry", "Apple")),
    "off_axis_gone": _case(_slicer("Product"), _select("Product", "banana", "pear")),
    "columns": _case(_slicer("Product"), _select("Product", "pear", "cherry"),
                     columns=["Product"]),
    "page": _case(_slicer("Product"), _select("Product", "Apple", "pear"), filters=["Product"]),
    "page_one": _case(_slicer("Product"), _select("Product", "pear"), filters=["Product"]),
    "page_all": _case(_slicer("Product"), filters=["Product"]),
    # the page field's own list used beside its slicer
    "page_chosen": _case(_slicer("Product"), _slicer("Region"), _PAGE, filters=["Product"]),
    "page_chosen_first": _case(_PAGE, _slicer("Product"), filters=["Product"]),
    "two_slicers": _case(_slicer("Region"), _slicer("Product"),
                         _select("Region", "East", "South"), _select("Product", "pear", "cherry")),
    # filters other than slicers: do they mark a slicer's items as without data
    "page_other": _case({"op": "pivot_settings", "pivot": "PT", "settings": [
                             {"field": "Code", "current_page": "3"}]},
                        _slicer("Region"), _slicer("Product"), filters=["Code"]),
    "label_other": _case({"op": "pivot_filter", "pivot": "PT", "field": "Region",
                          "type": "caption_equals", "value1": "South"},
                         _slicer("Product")),
    # a second table on the cache, with slicers of its own or none
    "copied": _case(_slicer("Region"), _slicer("Product"), _COPY,
                    _select("Region", "East"), _select("Product", "pear", "Apple", again="1")),
    "beside": _case(_COPY, _slicer("Region"), _select("Region", "East", "South")),
    "timeline": _case(_slicer("Region"), _timeline()),
    "timeline_rows": _case(_timeline(), rows=["Date"]),
    "timeline_own_slicer": _case(_slicer("Region"), _slicer("Date"), _timeline()),
    "timeline_none": _case(_slicer("Region"), _timeline(None)),
    "timeline_selected": _case(_slicer("Region"), _slicer("Product"), _timeline(),
                               _select("Product", "pear", "cherry")),
    "timeline_page": _case(_timeline(), filters=["Product"]),
    "timeline_beside": _case(_COPY, _slicer("Region"), _timeline()),
    # a second table, PT2, on a cache of its own
    "two_caches": _case({"op": "pivot_table", "source": f"Data!{REF}", "destination": "Pivot!H3",
                         "name": "PT2", "rows": ["Region"],
                         "values": [{"field": "Amount", "function": "sum"}]},
                        _slicer("Region"), _select("Region", "East", "South")),
    # a field of every kind of value, as capture pivot_refresh's case order has them
    "kinds": {"rows": ["One"], "columns": [], "filters": [], "steps": [_slicer("Key")],
              "data": pivot_refresh.CASES["order"], "values": "One"},
}  # fmt: skip


_DATA: dict[str, Any] = {"before": BEFORE, "after": AFTER, "cells": {}}


def ref(case: str) -> str:
    """The source's range."""
    return pivot_refresh._ref((CASES[case].get("data") or _DATA)["before"])


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        pivot_refresh._book(out[case], CASES[case].get("data") or _DATA)
    return out


_PARTS = ("xl/pivotCache/", "xl/pivotTables/", "xl/slicerCaches/", "xl/timelineCaches/",
          "xl/slicers/", "xl/timelines/")  # fmt: skip


def records(data: bytes) -> list[list[str]]:
    """The pivot, slicer and timeline parts by name, and the ``Pivot`` sheets' cells."""
    import xlio

    out = []
    with zipfile.ZipFile(io.BytesIO(anonymous(data))) as z:
        for name in sorted(z.namelist()):
            if name.startswith(_PARTS) and not name.endswith(".rels"):
                text = re.sub(r'\brefreshedDate="[^"]*"', 'refreshedDate="*"',
                              z.read(name).decode())  # fmt: skip
                out.append(["part", name, _one_line(text)])
    with xlio.open(io.BytesIO(data)) as book:
        formats = book.styles.cell_formats
        for sheet in book:
            if not sheet.name.startswith("Pivot"):
                continue
            for cell in sheet.cells():
                xf = formats[cell.style] if cell.style < len(formats) else None
                form = "" if xf is None else f"{xf.number_format_id}:{xf.number_format or ''}"
                out.append(["cell", f"{sheet.name}!{cell.column},{cell.row}",
                            f"{cell.value!r}\t{cell.type}\t{form}\t"
                            f"{pivot_refresh._xf(data, cell.style)}"])  # fmt: skip
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    out: dict[str, list[dict[str, object]]] = {}
    for k, (name, case) in enumerate(CASES.items()):
        build: dict[str, object] = {
            "op": "pivot_table", "source": f"Data!{ref(name)}", "destination": "Pivot!A3",
            "name": "PT",
            "values": [{"field": case.get("values", "Amount"), "function": "sum"}],
        }  # fmt: skip
        build |= {axis: case[axis] for axis in ("rows", "columns", "filters") if case[axis]}
        out[name] = [
            build,
            *case["steps"],
            {"op": "save_as", "name": f"case{k:02d}.before.xlsx", "format": "xlsx"},
            {"op": "copy_range", "range": f"Next!{ref(name)}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, build a pivot table, add slicers and a timeline to it, choose "
        "items and dates in them and save a copy, copy a changed source over the pivot's source, "
        "refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_slicers.tsv``, its job, and the kept builds."""
    FILES.mkdir(parents=True, exist_ok=True)
    for k, name in enumerate(CASES):
        path = result / "artifacts" / f"case{k:02d}.before.xlsx"
        if path.exists():
            (FILES / f"{name}.before.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_slicers.py), builds the pivot table, adds the case's slicers and timeline",
        "  and chooses in them (pivot_table, slicer, timeline, slicer_select), saves a copy (kept",
        "  stripped as tests/files/pivot_slicers/<case>.before.xlsx), copies the changed source",
        "  over the pivot's source, refreshes the pivot table and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_slicers.py", method, job, result, _steps(),
                          records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_slicers.tsv``, from the kept builds."""
    method = (
        "each case's copy kept from the Windows job (tests/files/pivot_slicers/"
        "<case>.before.xlsx) opened, the changed source copied over the pivot's source and the "
        "pivot table refreshed through AppleScript (copy range, refresh table), and an .xlsx "
        "copy saved"
    )
    cases = [c for c in CASES if (FILES / f"{c}.before.xlsx").exists()]
    return pivot_totals.mac_refreshes(
        SUITE, "capture/pivot_slicers.py", cases,
        lambda case: (FILES / f"{case}.before.xlsx").read_bytes(), ref, method,
        records, '"PT"',
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
