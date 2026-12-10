"""What Excel does at a refresh to a field off a pivot table that a value is shown relative to.

    uv run python -m capture.pivot_off_base write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_off_base read JOB_DIR RESULT_DIR  # windows/<suite>.tsv

As ``capture/pivot_off_refresh.py``, over its records: each case builds its table (Region and
Product on the rows, Channel on the columns, Sum of Amount) and shows the value relative to Region
by one of the forms of Show Values As (``CASES``): the difference from an item the changed source
still has, from one it lost, from the previous item, a percentage of an item, a percentage
difference, or, with no item, a running total. Region is then taken off the table, the table
refreshed over the changed source, and the field put back; a copy is saved after each, and the
build's kept (stripped, as ``tests/files/pivot_off_base/<case>.xlsx``).
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, cli, pivot_off_refresh, pivot_refresh
from capture.fixtures import strip
from capture.pivot_field_moves import Step, _copy, _settings, _to, records
from capture.pivot_load import anonymous
from capture.pivot_off_refresh import _DATA, NEXT, RP, _table

SUITE = "pivot_off_base"
FILES = pivot_off_refresh.FILES.parent / SUITE


def _shown(calculation: str, item: str | None = None) -> Step:
    given = {"data_field": "Sum of Amount", "calculation": calculation, "base_field": "Region"}
    return _settings(given | ({} if item is None else {"base_item": item}))


CASES: dict[str, Step] = {
    "difference": _shown("difference_from", "West"),
    "difference_gone": _shown("difference_from", "East"),
    "previous": _shown("difference_from", "(previous)"),
    "percent": _shown("percent_of", "West"),
    "percent_difference": _shown("percent_difference_from", "West"),
    "running": _shown("running_total"),
}


def _steps() -> dict[str, list[Step]]:
    out: dict[str, list[Step]] = {}
    for k, (case, shown) in enumerate(CASES.items()):
        every = [_table(RP), shown]
        for n, done in enumerate(([], [_to("Region", "hidden")], NEXT, [_to("Region", "rows", 1)])):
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
        f"{SUITE}: open a workbook, build a pivot table whose value is shown relative to a field, "
        "take the field off, refresh the table over a changed source and put the field back, "
        "saving a copy after each"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_off_base.tsv``, its job, and the kept builds."""
    FILES.mkdir(parents=True, exist_ok=True)
    numbers = {case: k for k, case in enumerate(CASES)}
    for case in CASES:
        path = result / "artifacts" / _copy(numbers[case], 0)
        if path.exists():
            (FILES / f"{case}.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of the source workbook (built by",
        "  capture/pivot_off_base.py), builds the case's pivot table, saves a copy (kept stripped",
        "  as tests/files/pivot_off_base/<case>.xlsx), and another after taking the field off (1),",
        "  refreshing over a changed source (2) and putting it back (3)",
    ]

    def every(case: str, _: bytes) -> list[list[str]]:
        out = []
        for n in (1, 2, 3):
            copy = (result / "artifacts" / _copy(numbers[case], n)).read_bytes()
            out += [[f"{n}:{row[0]}", *row[1:]] for row in records(copy)]
        return out

    return apply_job.read(SUITE, "capture/pivot_off_base.py", method, job, result, _steps(),
                          records, case_records=every)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
