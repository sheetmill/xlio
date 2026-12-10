"""What Excel writes refreshing filtered, grouped, sorted and calculated pivot tables whose source
renamed a header or gained a column.

    uv run python -m capture.pivot_source_driven write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_source_driven read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_source_driven mac                      # <suite>.tsv

Each case's base is a table Excel built for another capture, with a slicer, a timeline, a filter,
calculated items or fields, a grouping, a sort by values or a value shown as another (``BASES``).
Each case renames a header (the driving field's, the data field's, one the table does not use) or
inserts a column before the first one of the source, then refreshes the table: on Windows by the
job's ``write``, ``insert`` and ``refresh_pivot``, operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript. Recorded per case: the pivot, slicer and timeline parts and the
``Pivot`` sheets' cells, as ``capture/pivot_slicers.py`` records them.
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, cli, pivot_options, pivot_slicers, pivot_totals

SUITE = "pivot_source_driven"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files"


def _cells(own: str, other: str, data: str) -> dict[str, str]:
    """The header cells renamed: the driving field's, another's, the data field's."""
    return {"own": own, "other": other, "data": data, "insert": "A"}


# base: (a file under tests/files, or a case of capture pivot_options, its source's cells changed)
BASES: dict[str, tuple[str, dict[str, str]]] = {
    "slicer": ("pivot_slicers/one.before", _cells("A1", "C1", "E1")),
    "timeline": ("pivot_slicers/timeline.before", _cells("D1", "C1", "E1")),
    "label": ("pivot_slicer_filters/label.before", _cells("A1", "C1", "E1")),
    "value": ("pivot_slicer_filters/value.before", _cells("A1", "C1", "E1")),
    "calc_item": ("pivot_calc_items/a_chain", _cells("A1", "B1", "D1")),
    "calc_sorted": ("pivot_calc_items/v_sort", _cells("A1", "B1", "D1")),
    "calc_field": ("pivot_calc/win3_h_rc", _cells("C1", "G1", "D1")),
    "dates": ("pivot_group/auto.grouped", _cells("A1", "B1", "C1")),
    "numbers": ("pivot_group/numbers_10.grouped", _cells("B1", "A1", "C1")),
    "by_hand": ("pivot_group/discrete.grouped", _cells("B1", "A1", "C1")),
    "sorted": ("sort_region_down", _cells("A1", "B1", "D1")),
    "running": ("run_region", _cells("A1", "B1", "D1")),
    "percent_of": ("of_region_1", _cells("A1", "B1", "D1")),
    "of_total": ("of_total", _cells("A1", "B1", "D1")),
}
# case: (base, change)
CASES: dict[str, tuple[str, str]] = {
    f"{base}_{change}": (base, change)
    for base in BASES
    for change in ("own", "other", "data", "insert")
}


def _base(case: str) -> bytes:
    name = BASES[CASES[case][0]][0]
    if "/" in name:
        return (FILES / f"{name}.xlsx").read_bytes()
    return pivot_options._base(name)


def records(data: bytes) -> list[list[str]]:
    return pivot_slicers.records(data)


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    out: dict[str, list[dict[str, object]]] = {}
    for case, (base, change) in CASES.items():
        cell = BASES[base][1][change]
        if change == "insert":
            steps: list[dict[str, object]] = [
                {"op": "insert", "range": f"Data!{cell}:{cell}"},
                {"op": "write", "range": f"Data!{cell}1:{cell}3", "values": [["New"], [5], [6]]},
            ]
        else:
            steps = [{"op": "write", "range": f"Data!{cell}", "values": [["Renamed"]]}]
        out[case] = [*steps, {"op": "refresh_pivot", "pivot": "PT"}]
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook with a pivot table, rename a header of its source or insert a "
        "column before it, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_source_driven.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_source_driven.py from a table Excel built), writes a header of the",
        "  source or inserts a column and writes its first cells (write, insert), refreshes the",
        "  pivot table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_source_driven.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_source_driven.tsv``."""
    method = (
        "each case's base (written by capture/pivot_source_driven.py from a table Excel for "
        "Windows built) opened, a header of the source set or a column inserted and its first "
        "cells set, the pivot table refreshed through AppleScript (value, insert into range, "
        "refresh table), and an .xlsx copy saved"
    )

    def change(case: str) -> str:
        base, kind = CASES[case]
        cell = BASES[base][1][kind]
        data = 'of worksheet "Data" of wb'
        if kind == "insert":
            values = '{{"New"}, {5}, {6}}'
            lines = (f'insert into range range "{cell}:{cell}" {data} shift shift to right\n'
                     f'set value of range "{cell}1:{cell}3" {data} to {values}\n')  # fmt: skip
        else:
            lines = f'set value of range "{cell}" {data} to "Renamed"\n'
        return lines + 'refresh table (pivot table "PT" of worksheet "Pivot" of wb)\n'

    return pivot_totals.mac_refreshes(
        SUITE,
        "capture/pivot_source_driven.py",
        list(CASES),
        _base,
        lambda _: None,
        method,
        records,
        body=change,
    )


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
