"""What Excel writes refreshing a pivot table while one of its fields is on no axis.

    uv run python -m capture.pivot_off_refresh write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_off_refresh read JOB_DIR RESULT_DIR  # windows/<suite>.tsv

Each case builds a pivot table over 24 records and dresses one of its fields (``CASES``): items
renamed and hidden, a sort, a format on its button or on an item, a slicer, a calculated item, a
grouping of its numbers, dates or items, or a second table that uses it too. A copy is kept
(stripped, as ``tests/files/pivot_off_refresh/<case>.xlsx``). Then the field is taken off the table,
a changed source (an item gone, one new, in every field) copied over the source and the table
refreshed, and the field put back, through the object model; a copy is saved after each, and
recorded as ``capture/pivot_field_moves.py`` records its own.
"""

from __future__ import annotations

import datetime
from pathlib import Path

from capture import apply_job, cli, pivot_refresh
from capture.fixtures import strip
from capture.pivot_field_moves import (
    _HIDE,
    _WAIT,
    Step,
    _copy,
    _keys,
    _painted,
    _settings,
    _text,
    _to,
    records,
)
from capture.pivot_load import anonymous

SUITE = "pivot_off_refresh"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
HEADER = ["Region", "Product", "Channel", "Size", "Date", "Amount"]


def _rows(
    regions: tuple[str, ...], products: tuple[str, ...], sizes: tuple[int, ...], year: int
) -> list[list[object]]:
    """24 records whose values are first seen out of order."""
    out: list[list[object]] = [list(HEADER)]
    for k in range(24):
        out.append([regions[k * 5 % 4], products[(k // 4 + k) % 3], ("Web", "Store")[k // 3 % 2],
                    sizes[k * 3 % 5], datetime.datetime(year, k * 7 % 12 + 1, k + 1),
                    10 * k + k * k % 7])  # fmt: skip
    return out


_DATA = {
    "before": _rows(("West", "East", "South", "North"), ("pear", "Apple", "cherry"),
                    (30, 5, 12, 47, 21), 2024),
    "after": _rows(("West", "Alpha", "South", "North"), ("pear", "kiwi", "cherry"),
                   (30, 8, 12, 47, 21), 2025),
    "cells": {},
}  # fmt: skip
_RANGE = pivot_refresh._ref(_DATA["before"])  # type: ignore[arg-type]
_GROUP = ({"chord": ["alt", "shift", "right"]}, {"wait": 3}, {"key": "enter"}, {"wait": 2})
_BY_HAND = ({"chord": ["alt", "shift", "right"]}, {"wait": 2})
_ITEM = (  # Fields, Items & Sets > Calculated Item, found by the search box
    {"chord": ["alt", "q"]}, {"wait": 2}, "Calculated Item", {"wait": 4}, {"key": "down"},
    {"key": "down"}, {"key": "enter"}, {"wait": 3}, "Both", {"key": "tab"}, "=pear+Apple",
    {"key": "enter"}, _WAIT, {"key": "enter"}, {"wait": 2},
)  # fmt: skip


def _table(rows: list[str], columns: tuple[str, ...] = ("Channel",)) -> Step:
    return {
        "op": "pivot_table", "source": f"Data!{_RANGE}", "destination": "Pivot!A3", "name": "PT",
        "rows": rows, **({"columns": list(columns)} if columns else {}),
        "values": [{"field": "Amount", "function": "sum"}],
    }  # fmt: skip


RP = ["Region", "Product"]
_DRESSED = [_text("A6", "Pears"), _keys("A7", *_HIDE)]
_SORTED = _settings({"field": "Region", "auto_sort": {"order": "descending"}})
# case: (what builds the table, the field taken off and put back, its place on the rows)
CASES: dict[str, tuple[list[Step], str, int]] = {
    "plain": ([_table(RP), *_DRESSED], "Product", 2),
    "button": ([_table(RP), *_painted(["A4"])], "Region", 1),
    "button_sorted": ([_table(RP), _SORTED, *_painted(["A4"])], "Region", 1),
    "button_items": ([_table(RP), _text("A5", "Eastern"), _keys("A9", *_HIDE), *_painted(["A4"])],
                     "Region", 1),
    "item": ([_table(RP), *_painted(["A5", "B5"])], "Region", 1),
    "slicer": ([_table(RP), {"op": "slicer", "pivot": "PT", "field": "Product", "sheet": "Pivot"},
                {"op": "slicer_select", "cache": "Slicer_Product", "selected": ["Apple", "pear"]}],
               "Product", 2),
    "calculated": ([_table(RP), _keys("A6", *_ITEM)], "Product", 2),
    "numbers": ([_table(["Region", "Size"]), _keys("A6", *_GROUP)], "Size", 2),
    "months": ([_table(["Region", "Date"]), _keys("A6", *_GROUP)], "Months (Date)", 2),
    "by_hand": ([_table(["Product", "Region"]), _keys("A6:A7", *_BY_HAND)], "Region2", 2),
    "by_hand_base": ([_table(["Product", "Region"]), _keys("A6:A7", *_BY_HAND)], "Region", 3),
    "shared": ([_table(RP), {"op": "copy_range", "range": "Pivot!A3:D20",
                             "destination": "Pivot!K3"}], "Product", 2),
}  # fmt: skip
NEXT: list[Step] = [
    {"op": "copy_range", "range": f"Next!{_RANGE}", "destination": "Data!A1"},
    {"op": "refresh_pivot", "pivot": "PT"},
]


def _steps() -> dict[str, list[Step]]:
    out: dict[str, list[Step]] = {}
    for k, (case, (build, field, place)) in enumerate(CASES.items()):
        every = list(build)
        for n, done in enumerate(([], [_to(field, "hidden")], NEXT, [_to(field, "rows", place)])):
            every += [*done, {"op": "save_as", "name": _copy(k, n), "format": "xlsx"}]
        out[case] = every
    return out


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        pivot_refresh._book(out[case], _DATA)
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, build a pivot table and dress one of its fields, take the "
        "field off, refresh the table over a changed source and put the field back, saving a copy "
        "after each"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_off_refresh.tsv``, its job, and the kept builds."""
    FILES.mkdir(parents=True, exist_ok=True)
    numbers = {case: k for k, case in enumerate(CASES)}
    for case in CASES:
        path = result / "artifacts" / _copy(numbers[case], 0)
        if path.exists():
            (FILES / f"{case}.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of the source workbook (built by",
        "  capture/pivot_off_refresh.py), builds and dresses the case's pivot table, saves a copy",
        "  (kept stripped as tests/files/pivot_off_refresh/<case>.xlsx), and another after taking",
        "  the field off (1), refreshing over a changed source (2) and putting it back (3)",
    ]

    def every(case: str, _: bytes) -> list[list[str]]:
        out = []
        for n in (1, 2, 3):
            copy = (result / "artifacts" / _copy(numbers[case], n)).read_bytes()
            out += [[f"{n}:{row[0]}", *row[1:]] for row in records(copy)]
        return out

    return apply_job.read(SUITE, "capture/pivot_off_refresh.py", method, job, result, _steps(),
                          records, case_records=every)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
