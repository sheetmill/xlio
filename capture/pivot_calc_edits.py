"""What Excel writes when calculated fields and items are added, changed and deleted.

    uv run python -m capture.pivot_calc_edits write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_calc_edits read JOB_DIR RESULT_DIR  # windows/<suite>.tsv

On ``capture/pivot_slicers.py``'s source the job builds a pivot table (``pivot_table``), makes what
the case starts from, saves a copy (kept stripped as
``tests/files/pivot_calc_edits/<case>.before.xlsx``), makes the edit and saves another, with no
refresh between. Each edit is a person's (``press_keys``): the Insert Calculated Field or Insert
Calculated Item dialog, opened by its name in the search box (Alt+Q), a name and a formula typed,
then Enter to add, Modify (Alt+M) or Delete (Alt+D), and OK. Operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md.
Windows only: Excel for Mac's AppleScript reaches neither dialog. Recorded as
``capture/pivot_slicers.py`` records its own.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_refresh
from capture import pivot_slicers as slicers
from capture.fixtures import strip
from capture.pivot_load import anonymous

SUITE = "pivot_calc_edits"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
Step = dict[str, Any]


def _dialog(command: str, cell: str, name: str, formula: str | None, button: str | None) -> Step:
    """The dialog ``command`` opens, a name and a formula typed, and its button pressed."""
    keys: list[Any] = [
        {"wait": 2}, {"chord": ["alt", "q"]}, {"wait": 3}, command, {"wait": 4}, {"key": "down"},
        {"key": "down"}, {"key": "enter"}, {"wait": 3}, name, {"wait": 1},
    ]  # fmt: skip
    if formula is not None:
        keys += [{"key": "tab"}, {"chord": ["ctrl", "a"]}, formula, {"wait": 1}]
    keys += [{"key": "enter"} if button is None else {"chord": ["alt", button]}, {"wait": 2}]
    return {"op": "press_keys", "sheet": "Pivot", "select": cell,
            "keys": [*keys, {"key": "enter"}, {"wait": 3}]}  # fmt: skip


def _field(name: str, formula: str | None, button: str | None = None, cell: str = "A4") -> Step:
    return _dialog("Calculated Field", f"Pivot!{cell}", name, formula, button)


def _item(name: str, formula: str | None, button: str | None = None, cell: str = "A4") -> Step:
    return _dialog("Calculated Item", f"Pivot!{cell}", name, formula, button)


_TWICE = _field("Twice", "=Amount*2")
_LESS = _field("Less", "=Amount-Code")
_EW = _item("EW", "=East+West")
_HALF = _item("Half", "=South/2")


def _case(edit: Step, *first: Step, **axes: Any) -> dict[str, Any]:
    return {"rows": ["Region"], **axes, "first": list(first), "edit": edit}


CASES: dict[str, dict[str, Any]] = {
    "field_add": _case(_TWICE),
    "field_add_columns": _case(_field("Twice", "=Amount*2", cell="A5"), columns=["Product"]),
    "field_add_second": _case(_LESS, _TWICE),
    "field_change": _case(_field("Twice", "=Amount*3", "m"), _TWICE),
    "field_delete": _case(_field("Twice", None, "d"), _TWICE),
    "field_delete_first": _case(_field("Twice", None, "d"), _TWICE, _LESS),
    "field_add_shared": _case(_TWICE, slicers._COPY),
    "field_delete_shared": _case(_field("Twice", None, "d"), _TWICE, slicers._COPY),
    "item_add": _case(_EW),
    "item_add_columns": _case(_item("EW", "=East+West", cell="B4"), rows=["Product"],
                              columns=["Region"]),
    "item_add_second": _case(_HALF, _EW),
    "item_change": _case(_item("EW", "=East-West", "m"), _EW),
    "item_delete": _case(_item("EW", None, "d"), _EW),
    "item_delete_first": _case(_item("EW", None, "d"), _EW, _HALF),
    "item_add_shared": _case(_EW, slicers._COPY),
    "item_add_sliced": _case(_EW, slicers._slicer("Region"), slicers._select("Region", "East")),
}  # fmt: skip


def before(case: str) -> bytes:
    """The workbook the edit starts from."""
    return (FILES / f"{case}.before.xlsx").read_bytes()


records = slicers.records


def _steps() -> dict[str, list[Step]]:
    out: dict[str, list[Step]] = {}
    for k, (name, case) in enumerate(CASES.items()):
        build: Step = {
            "op": "pivot_table", "source": f"Data!{slicers.REF}", "destination": "Pivot!A3",
            "name": "PT", "values": [{"field": "Amount", "function": "sum"}],
        }  # fmt: skip
        build |= {axis: case[axis] for axis in ("rows", "columns") if axis in case}
        kept = {"op": "save_as", "name": f"case{k:02d}.before.xlsx", "format": "xlsx"}
        out[name] = [build, *case["first"], kept, case["edit"]]
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, build a pivot table, add, change or delete a calculated field "
        "or item in Excel's dialog by key presses and save an .xlsx copy"
    )
    base = out / f"{job_id}.base.xlsx"
    out.mkdir(parents=True, exist_ok=True)
    pivot_refresh._book(base, slicers._DATA)
    return apply_job.write(job_id, out, purpose, _steps(), base)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_calc_edits.tsv``, its job, and the kept builds."""
    FILES.mkdir(parents=True, exist_ok=True)
    for k, name in enumerate(CASES):
        path = result / "artifacts" / f"case{k:02d}.before.xlsx"
        if path.exists():
            (FILES / f"{name}.before.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of one base (built by",
        "  capture/pivot_slicers.py), builds the case's pivot table and what the edit starts from,",
        "  saves a copy (kept stripped as tests/files/pivot_calc_edits/<case>.before.xlsx), adds,",
        "  changes or deletes a calculated field or item in Excel's dialog by key presses",
        "  (press_keys) and saves an .xlsx copy, not refreshed",
    ]
    return apply_job.read(SUITE, "capture/pivot_calc_edits.py", method, job, result, _steps(),
                          records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
