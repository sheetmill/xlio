"""What Excel writes grouping and ungrouping a field of a pivot table that exists.

    uv run python -m capture.pivot_regroup write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_regroup read JOB_DIR RESULT_DIR  # windows/<suite>.tsv

Each case builds a pivot table over the 24 records of ``capture/pivot_off_refresh.py``, dresses its
field perhaps, and copies it beside itself, so that two tables share the cache; the first, ``PT``,
then has its fields moved in some cases. A copy is kept (stripped, as
``tests/files/pivot_regroup/<case>.xlsx``). Then a field is grouped from one of the two tables by a
person's keys (Alt+Shift+Right, the Grouping dialog: dates by months, or by months, quarters and
years; numbers by the steps the dialog offers, then by 20; items by hand), and ungrouped
(Alt+Shift+Left); a copy is saved after each, and recorded as ``capture/pivot_field_moves.py``
records its own, both tables' parts and cells.
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, cli, pivot_refresh
from capture.fixtures import strip
from capture.pivot_field_moves import (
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
from capture.pivot_off_refresh import _BY_HAND, _DATA, _GROUP, _table

SUITE = "pivot_regroup"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
_UNGROUP = ({"chord": ["alt", "shift", "left"]}, {"wait": 2})
_WAIT = {"wait": 1}
_PERIODS = (  # the dialog's list: Months chosen already, then Quarters and Years
    {"chord": ["alt", "shift", "right"]}, {"wait": 3}, {"chord": ["alt", "b"]}, _WAIT,
    {"key": "down"}, {"key": "space"}, {"key": "down"}, {"key": "space"}, _WAIT, {"key": "enter"},
    {"wait": 2},
)  # fmt: skip
_BY_20 = ({"chord": ["alt", "shift", "right"]}, {"wait": 3}, {"chord": ["alt", "b"]}, _WAIT, "20",
          {"key": "enter"}, {"wait": 2})  # fmt: skip


def _beside(last: int, column: str = "D") -> Step:
    return {"op": "copy_range", "range": f"Pivot!A3:{column}{last}", "destination": "Pivot!K3"}


_DATES = [_table(["Date"], ()), _beside(28, "B")]
_REGIONS = [_table(["Region"], ()), _beside(8, "B")]
# case: (what builds the tables, the table grouped from ("" the copy), the steps)
CASES: dict[str, tuple[list[Step], str, list[Step]]] = {
    "dates": (_DATES, "PT", [_keys("A4", *_GROUP), _keys("A4", *_UNGROUP)]),
    "dates_periods": ([_table(["Date", "Region"]), _beside(53)], "PT",
                      [_keys("A5", *_PERIODS), _keys("A5", *_UNGROUP)]),
    "dates_columns": ([*_DATES, _settings({"field": "Region", "orientation": "rows"},
                                          {"field": "Date", "orientation": "columns"})], "",
                      [_keys("K4", *_PERIODS), _keys("K4", *_UNGROUP)]),
    "dates_page": ([*_DATES, _settings({"field": "Region", "orientation": "rows"},
                                       {"field": "Date", "orientation": "filters"})], "",
                   [_keys("K4", *_GROUP), _keys("K4", *_UNGROUP)]),
    "dates_off": ([*_DATES, _settings({"field": "Region", "orientation": "rows"},
                                      {"field": "Date", "orientation": "hidden"})], "",
                  [_keys("K4", *_GROUP), _keys("K4", *_UNGROUP)]),
    "dates_dressed": ([_table(["Date", "Region"]),
                       _settings({"field": "Date", "auto_sort": {"order": "descending"},
                                  "subtotals": ["sum"], "caption": "Day"}),
                       *_painted(["A5", "B5", "A6", "B6"])], "PT",
                      [_keys("A5", *_GROUP), _keys("A5", *_UNGROUP)]),
    "numbers": ([_table(["Size"]), _beside(10)], "PT",
                [_keys("A5", *_GROUP), _keys("A5", *_BY_20), _keys("A5", *_UNGROUP)]),
    "numbers_dressed": ([_table(["Size", "Region"]),
                         _settings({"field": "Size", "auto_sort": {"order": "descending"},
                                    "subtotals": ["sum"], "caption": "Sz"}), _text("A5", "Big"),
                         *_painted(["A5", "B5", "A6", "B6", "A4"])], "PT",
                        [_keys("A5", *_GROUP), _keys("A5", *_UNGROUP)]),
    "numbers_off": ([_table(["Size"], ()), _beside(9, "B"),
                     _settings({"field": "Region", "orientation": "rows"},
                               {"field": "Size", "orientation": "hidden"})], "",
                    [_keys("K4", *_GROUP), _keys("K4", *_UNGROUP)]),
    "by_hand": (_REGIONS, "PT", [_keys("A4:A5", *_BY_HAND), _keys("A4", *_UNGROUP)]),
    "by_hand_columns": ([*_REGIONS, _settings({"field": "Product", "orientation": "rows"},
                                              {"field": "Region", "orientation": "columns"})], "",
                        [_keys("K4:K5", *_BY_HAND), _keys("K4", *_UNGROUP)]),
    "by_hand_dressed": ([_table(["Region", "Product"]),
                         _settings({"field": "Region", "auto_sort": {"order": "descending"},
                                    "subtotals": ["max"], "caption": "Area"}),
                         _text("A5", "Westy"), *_painted(["A5", "B5", "A6", "A4"])], "PT",
                        [_keys("A6:A7", *_BY_HAND), _to("Product", "hidden")]),
}  # fmt: skip


def _steps() -> dict[str, list[Step]]:
    out: dict[str, list[Step]] = {}
    for k, (case, (build, _, steps)) in enumerate(CASES.items()):
        every: list[Step] = [*build, {"op": "save_as", "name": _copy(k, 0), "format": "xlsx"}]
        for n, step in enumerate(steps, 1):
            every += [step, {"op": "save_as", "name": _copy(k, n), "format": "xlsx"}]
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
        f"{SUITE}: open a workbook, build a pivot table and copy it beside itself, then group a "
        "field by the Grouping dialog or by hand and ungroup it, saving a copy after each"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_regroup.tsv``, its job, and the kept builds."""
    FILES.mkdir(parents=True, exist_ok=True)
    numbers = {case: k for k, case in enumerate(CASES)}
    for case in CASES:
        path = result / "artifacts" / _copy(numbers[case], 0)
        if path.exists():
            (FILES / f"{case}.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of the source workbook (built by",
        "  capture/pivot_off_refresh.py), builds and dresses the case's pivot table, copies it",
        "  beside itself, saves a copy (kept stripped as tests/files/pivot_regroup/<case>.xlsx),",
        "  and another after each grouping or ungrouping by keys (press_keys)",
    ]

    def every(case: str, _: bytes) -> list[list[str]]:
        out = []
        for n in range(1, len(CASES[case][2]) + 1):
            copy = (result / "artifacts" / _copy(numbers[case], n)).read_bytes()
            out += [[f"{n}:{row[0]}", *row[1:]] for row in records(copy)]
        return out

    return apply_job.read(SUITE, "capture/pivot_regroup.py", method, job, result, _steps(),
                          records, case_records=every)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
