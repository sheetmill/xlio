"""What Excel writes making a second pivot table over a source that has one: on the first's cache.

    uv run python -m capture.pivot_join write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_join read JOB_DIR RESULT_DIR  # windows/<suite>.tsv

Each case builds a pivot table ``PT`` over the 24 records of ``capture/pivot_off_refresh.py`` and
dresses it (``CASES``), and keeps a copy (stripped, as ``tests/files/pivot_join/<case>.xlsx``). Then
a person's keys make another: the source selected, Insert > PivotTable, the dialog taken as it opens
(Enter: an empty pivot table on a new sheet, here renamed ``Pivot2``), which Excel puts on the first
one's cache without asking; its fields are placed through the object model (``pivot_settings``).
Recorded as ``capture/pivot_field_moves.py`` records its own: both tables' parts and the cells of
both sheets, and the cache.
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, cli, pivot_refresh
from capture.fixtures import strip
from capture.pivot_field_moves import Step, _copy, _keys, _settings, _text, _to, records
from capture.pivot_load import anonymous
from capture.pivot_off_refresh import _BY_HAND, _DATA, _GROUP, _ITEM, _RANGE, _table

SUITE = "pivot_join"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
_WAIT = {"wait": 1}
_INSERT: Step = {
    "op": "press_keys", "sheet": "Data", "select": _RANGE,
    "keys": [{"key": "alt"}, _WAIT, "n", _WAIT, "v", _WAIT, "t", {"wait": 3}, {"key": "enter"},
             {"wait": 4}],
}  # fmt: skip


def _second(*settings: dict[str, object]) -> Step:
    values = {"add_data_field": "Amount", "function": "sum"}
    return {"op": "pivot_settings", "pivot": "", "settings": [*settings, values]}


def _on(field: str, axis: str) -> dict[str, object]:
    return {"field": field, "orientation": axis}


_OTHER = _second(_on("Product", "rows"), _on("Channel", "columns"))
# case: (the first table, the second's fields)
CASES: dict[str, tuple[list[Step], Step]] = {
    "same_fields": ([_table(["Region", "Product"])], _OTHER),
    "new_fields": ([_table(["Region"], ())], _OTHER),
    "dressed": ([_table(["Product", "Region"]), _text("A5", "Pears"),
                 _settings({"field": "Product", "auto_sort": {"order": "descending"}})], _OTHER),
    "grouped": ([_table(["Date"], ()), _keys("A4", *_GROUP)],
                _second(_on("Months (Date)", "rows"), _on("Region", "columns"))),
    "grouped_unused": ([_table(["Date"], ()), _keys("A4", *_GROUP)], _OTHER),
    "numbers": ([_table(["Size"], ()), _keys("A4", *_GROUP)], _second(_on("Size", "rows"))),
    "by_hand": ([_table(["Region"], ()), _keys("A4:A5", *_BY_HAND)],
                _second(_on("Region", "rows"))),
    "calculated": ([_table(["Region", "Product"]), _keys("A6", *_ITEM)], _OTHER),
    "emptied": ([_table(["Region", "Product"]), _to("Product", "hidden"),
                 {"op": "refresh_pivot", "pivot": "PT"}], _OTHER),
}  # fmt: skip


def _steps() -> dict[str, list[Step]]:
    out: dict[str, list[Step]] = {}
    for k, (case, (build, second)) in enumerate(CASES.items()):
        out[case] = [
            *build, {"op": "save_as", "name": _copy(k, 0), "format": "xlsx"}, _INSERT,
            {"op": "rename_sheet", "sheet": "Sheet1", "name": "Pivot2"},
            {**second, "pivot": f"PivotTable{k + 1}"},  # Excel counts them through its session
            {"op": "save_as", "name": _copy(k, 1), "format": "xlsx"},
        ]  # fmt: skip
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
        f"{SUITE}: open a workbook, build a pivot table, then make a second over the same source "
        "with Insert > PivotTable and place its fields, and save a copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_join.tsv``, its job, and the kept builds."""
    FILES.mkdir(parents=True, exist_ok=True)
    numbers = {case: k for k, case in enumerate(CASES)}
    for case in CASES:
        path = result / "artifacts" / _copy(numbers[case], 0)
        if path.exists():
            (FILES / f"{case}.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of the source workbook (built by",
        "  capture/pivot_off_refresh.py), builds and dresses the case's pivot table, saves a copy",
        "  (kept stripped as tests/files/pivot_join/<case>.xlsx), makes a second one by keys",
        "  (press_keys: Insert > PivotTable), places its fields (pivot_settings) and saves a copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_join.py", method, job, result, _steps(), records)


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
