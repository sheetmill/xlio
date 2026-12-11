"""What Excel writes for slicers and timelines on grouped fields, and grouping a field that has one.

    uv run python -m capture.pivot_grouped_slicers write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_grouped_slicers read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_grouped_slicers mac                      # <suite>.tsv

The source is ``capture/pivot_slicers.py``'s (Region, Product, Code, Date, Amount), and the changed
one it copies over it. Each case builds a pivot table, groups a field by a person's keys
(Alt+Shift+Right: dates by months, or by months, quarters and years; numbers by steps of 10; items
by hand) or leaves that to a later step, and takes its steps one after another: a slicer or a
timeline added (``slicer``, ``timeline``), items or dates chosen (``slicer_select``, ``timeline``),
a field grouped or ungrouped (Alt+Shift+Left), a field moved (``pivot_settings``), the changed
source copied and the table refreshed (``copy_range``, ``refresh_pivot``); operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md.
A copy is saved before the steps and after each, and kept stripped
(``tests/files/pivot_grouped_slicers/<case>.<step>.xlsx``); recorded after each as
``capture/pivot_slicers.py`` records it. On the Mac, whose AppleScript makes no slicer, the copy
before each refresh is refreshed (copy range, refresh table).
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_refresh, pivot_totals
from capture import pivot_slicers as slicers
from capture.fixtures import strip
from capture.pivot_field_moves import _keys, _settings
from capture.pivot_load import anonymous
from capture.pivot_off_refresh import _BY_HAND, _GROUP
from capture.pivot_regroup import _PERIODS, _UNGROUP

SUITE = "pivot_grouped_slicers"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
Step = dict[str, Any]
REF = slicers.REF
_slicer, _select, _timeline = slicers._slicer, slicers._select, slicers._timeline
_REFRESH = "refresh"
_BY_10 = ({"chord": ["alt", "shift", "right"]}, {"wait": 3}, {"chord": ["alt", "b"]}, {"wait": 1},
          "10", {"key": "enter"}, {"wait": 2})  # fmt: skip
_YEARS, _QUARTERS, _MONTHS = "Years (Date)", "Quarters (Date)", "Months (Date)"


def _build(*rows: str, filters: tuple[str, ...] = ()) -> Step:
    build: Step = {
        "op": "pivot_table", "source": f"Data!{REF}", "destination": "Pivot!A3", "name": "PT",
        "values": [{"field": "Amount", "function": "sum"}], "rows": list(rows),
    }  # fmt: skip
    return build | ({"filters": list(filters)} if filters else {})


def _chosen(field: str, *items: str) -> Step:
    """Items chosen in the slicer of ``field``, its cache named as Excel names it."""
    name = "".join(c if c.isalnum() else "_" for c in field).removesuffix("_")
    return {"op": "slicer_select", "cache": f"Slicer_{name}", "selected": list(items)}


_OFF: tuple[Step, ...] = (
    _settings(
        {"field": "Region", "orientation": "rows"}, {"field": "Date", "orientation": "hidden"}
    ),
)
_M = [_build("Date"), _keys("A4", *_GROUP)]
_P = [_build("Date"), _keys("A4", *_PERIODS)]
# case: (what is built, the steps)
CASES: dict[str, tuple[list[Step], list[Any]]] = {
    "months": (_M, [_slicer(_MONTHS), _chosen(_MONTHS, "Jan", "Mar"), _REFRESH]),
    "months_all": ([*_M, _slicer(_MONTHS)], [_REFRESH]),
    "months_dates": (_M, [_slicer("Date"), _REFRESH]),
    "months_other": ([*_M, _slicer("Region")], [_chosen("Region", "East", "South"), _REFRESH]),
    "periods_years": (_P, [_slicer(_YEARS), _chosen(_YEARS, "2025"), _REFRESH]),
    "periods_two": ([*_P, _slicer(_YEARS), _slicer(_MONTHS)],
                    [_chosen(_YEARS, "2024"), _chosen(_MONTHS, "Mar", "Nov"), _REFRESH]),
    "periods_off": ([*_P, _settings({"field": "Region", "orientation": "rows"},
                                    {"field": _YEARS, "orientation": "hidden"},
                                    {"field": _QUARTERS, "orientation": "hidden"},
                                    {"field": _MONTHS, "orientation": "hidden"})],
                    [_slicer(_YEARS), _chosen(_YEARS, "2024"), _REFRESH]),
    "timeline_months": (_M, [_timeline(), _REFRESH]),
    "timeline_periods": (_P, [_timeline(), _REFRESH]),
    "timeline_years": ([*_P, _slicer(_YEARS), _timeline()], [_chosen(_YEARS, "2024"), _REFRESH]),
    "timeline_region": ([*_P, _slicer("Region"), _timeline()],
                        [_chosen("Region", "East", "South"), _REFRESH]),
    "numbers": ([_build("Code"), _keys("A4", *_BY_10)],
                [_slicer("Code"), _chosen("Code", "2-11"), _REFRESH]),
    "by_hand": ([_build("Region"), _keys("A4:A5", *_BY_HAND)],
                [_slicer("Region2"), _chosen("Region2", "Group1"), _slicer("Region"), _REFRESH]),
    "page_years": ([*_P, _settings({"field": _YEARS, "orientation": "filters"})],
                   [_slicer(_YEARS), _chosen(_YEARS, "2025"), _REFRESH]),
    "beside": ([*_M, {"op": "copy_range", "range": "Pivot!A3:B14", "destination": "Pivot!K3"},
                _slicer(_MONTHS)], [_chosen(_MONTHS, "Jan", "Mar"), _REFRESH]),
    "group_sliced": ([_build("Date"), _slicer("Region"), _slicer("Date")],
                     [_chosen("Region", "East", "South"), _keys("A4", *_GROUP)]),
    "group_dates_chosen": ([_build("Region"), _slicer("Date"), _build("Date") | {
        "destination": "Pivot!K3", "name": "PT2"}], [_keys("K4", *_GROUP)]),
    "group_timeline": ([_build("Date"), _timeline()],
                       [_keys("A4", *_GROUP), _keys("A4", *_UNGROUP)]),
    "group_timeline_periods": ([_build("Date"), _timeline()],
                               [_keys("A4", *_PERIODS), _keys("A4", *_UNGROUP)]),
    "group_numbers": ([_build("Code"), _slicer("Code")],
                      [_chosen("Code", "3", "10"), _keys("A4", *_BY_10)]),
    "group_by_hand": ([_build("Region"), _slicer("Region")],
                      [_chosen("Region", "East", "North", "South"), _keys("A4:A5", *_BY_HAND)]),
    "ungroup_months": ([*_M, _slicer(_MONTHS)], [_chosen(_MONTHS, "Jan", "Mar"),
                                                _keys("A4", *_UNGROUP)]),
    "ungroup_periods": ([*_P, _slicer(_YEARS), _slicer(_MONTHS)], [_keys("A4", *_UNGROUP)]),
    "ungroup_numbers": ([_build("Code"), _keys("A4", *_BY_10), _slicer("Code")],
                        [_chosen("Code", "2-11"), _keys("A4", *_UNGROUP)]),
    "ungroup_by_hand": ([_build("Region"), _keys("A4:A5", *_BY_HAND), _slicer("Region2")],
                        [_chosen("Region2", "Group1"), _keys("A4", *_UNGROUP)]),
}  # fmt: skip


def _copy(k: int, n: int) -> str:
    return f"case{k:02d}.{n}.xlsx"


def _steps() -> dict[str, list[Step]]:
    out: dict[str, list[Step]] = {}
    for k, (case, (build, steps)) in enumerate(CASES.items()):
        every: list[Step] = [*build, {"op": "save_as", "name": _copy(k, 0), "format": "xlsx"}]
        for n, step in enumerate(steps, 1):
            every += [
                {"op": "copy_range", "range": f"Next!{REF}", "destination": "Data!A1"},
                {"op": "refresh_pivot", "pivot": "PT"},
            ] if step == _REFRESH else [step]  # fmt: skip
            every.append({"op": "save_as", "name": _copy(k, n), "format": "xlsx"})
        out[case] = every
    return out


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        pivot_refresh._book(out[case], slicers._DATA)
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, build a pivot table, group a field, add slicers and timelines "
        "on grouped fields and choose in them, group and ungroup a field that has one, refresh "
        "over a changed source, saving a copy after each"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_grouped_slicers.tsv``, its job, and the kept copies."""
    FILES.mkdir(parents=True, exist_ok=True)
    numbers = {case: k for k, case in enumerate(CASES)}
    for case, (_, steps) in CASES.items():
        for n in range(len(steps)):  # each a step starts from
            path = result / "artifacts" / _copy(numbers[case], n)
            if path.exists():
                (FILES / f"{case}.{n}.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of the source workbook (built by",
        "  capture/pivot_grouped_slicers.py), builds the case's pivot table, its groups, slicers",
        "  and timelines, and takes its steps, saving a copy before them and after each (kept",
        "  stripped as tests/files/pivot_grouped_slicers/<case>.<step>.xlsx)",
    ]

    def every(case: str, _: bytes) -> list[list[str]]:
        out = []
        for n in range(1, len(CASES[case][1]) + 1):
            copy = (result / "artifacts" / _copy(numbers[case], n)).read_bytes()
            out += [[f"{n}:{row[0]}", *row[1:]] for row in slicers.records(copy)]
        return out

    return apply_job.read(SUITE, "capture/pivot_grouped_slicers.py", method, job, result, _steps(),
                          slicers.records, case_records=every)  # fmt: skip


def refreshed(case: str) -> Path:
    """The kept copy its refresh starts from."""
    return FILES / f"{case}.{CASES[case][1].index(_REFRESH)}.xlsx"


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_grouped_slicers.tsv``, from the kept copies."""
    method = (
        "each case's copy kept from the Windows job before its refresh "
        "(tests/files/pivot_grouped_slicers/) opened, the changed source copied over the pivot's "
        "source and the pivot table refreshed through AppleScript (copy range, refresh table), and "
        "an .xlsx copy saved"
    )
    cases = [c for c, (_, steps) in CASES.items() if _REFRESH in steps and refreshed(c).exists()]
    return pivot_totals.mac_refreshes(
        SUITE, "capture/pivot_grouped_slicers.py", cases,
        lambda case: refreshed(case).read_bytes(), lambda _: REF, method, slicers.records, '"PT"',
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
