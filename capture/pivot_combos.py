"""What Excel writes building and refreshing pivot tables with nested rows and column fields.

    uv run python -m capture.pivot_combos write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_combos read JOB_DIR RESULT_DIR  # windows/pivot_combos.tsv
    uv run python -m capture.pivot_combos mac                      # pivot_combos.tsv

As ``capture/pivot_refresh.py`` does, for the combinations it leaves out: two row fields with a
column field, two data fields with a column field (the values beside each column item), two row
fields with two data fields, and all three. Each case's base (XlsxWriter's) holds the source on
sheet ``Data`` and the changed source on ``Next``. On Windows the job's ``pivot_table`` builds the
pivot table ``PT`` at ``Pivot!A3`` and saves a copy (kept stripped as
``tests/files/pivot_combos/<case>.before.xlsx``), then ``copy_range`` copies ``Next`` over
``Data``, ``refresh_pivot`` refreshes ``PT`` and an ``.xlsx`` copy is saved (kept as
``<case>.after.xlsx``), operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md.
On the Mac each kept ``before`` copy is refreshed through AppleScript as in
``capture/pivot_totals.py``. Recorded per case: the pivot parts and sheet ``Pivot``'s cells, as
``capture/pivot_refresh.py`` records them.
"""

from __future__ import annotations

from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_refresh, pivot_totals
from capture.fixtures import strip
from capture.pivot_load import anonymous

SUITE = "pivot_combos"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / "pivot_combos"
H = ["Region", "Product", "Channel", "Amount"]
COMBO = [H, ["East", "Apple", "Web", 10], ["East", "Banana", "Store", 20],
         ["West", "Apple", "Web", 30], ["West", "Cherry", "Store", 40],
         ["North", "Banana", "Web", 50], ["East", "Apple", "Store", 5],
         ["West", "Apple", "Store", 7]]  # fmt: skip
COMBO_AFTER = [r[:] for r in COMBO]
COMBO_AFTER[1][3] = 11
COMBO_AFTER[5][1] = "Kiwi"
COMBO_AFTER[6][2] = "Phone"
TWO = [("Amount", "sum"), ("Amount", "count")]

CASES: dict[str, dict[str, Any]] = {
    "nest_col": {"rows": ["Region", "Product"], "cols": ["Channel"], "values": TWO[:1]},
    "values_col": {"rows": ["Region"], "cols": ["Channel"], "values": TWO},
    "nest_values": {"rows": ["Region", "Product"], "cols": [], "values": TWO},
    "nest_col_values": {"rows": ["Region", "Product"], "cols": ["Channel"], "values": TWO},
}
for _case in CASES.values():
    _case.update(before=COMBO, after=COMBO_AFTER, cells={})
REF = pivot_refresh._ref(COMBO)


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for name, case in CASES.items():
        out[name] = folder / f"pivot_combos_{name}.xlsx"
        pivot_refresh._book(out[name], case)
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    out: dict[str, list[dict[str, object]]] = {}
    for k, (name, case) in enumerate(CASES.items()):
        build: dict[str, object] = {
            "op": "pivot_table", "source": f"Data!{REF}", "destination": "Pivot!A3",
            "name": "PT", "rows": case["rows"],
            "values": [{"field": f, "function": fn} for f, fn in case["values"]],
        }  # fmt: skip
        if case["cols"]:
            build["columns"] = case["cols"]
        out[name] = [
            build,
            {"op": "save_as", "name": f"case{k:02d}.before.xlsx", "format": "xlsx"},
            {"op": "copy_range", "range": f"Next!{REF}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, build a pivot table and save a copy, copy a changed source "
        "over the pivot's source, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_combos.tsv``, its job, and the kept workbooks."""
    FILES.mkdir(parents=True, exist_ok=True)
    for k, name in enumerate(CASES):
        for stage, saved in (("before", f"case{k:02d}.before.xlsx"),
                             ("after", f"case{k:02d}.saved.xlsx")):  # fmt: skip
            path = result / "artifacts" / saved
            if path.exists():
                (FILES / f"{name}.{stage}.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_combos.py), builds the pivot table, saves a copy (kept stripped as",
        "  tests/files/pivot_combos/<case>.before.xlsx), copies the changed source over the",
        "  pivot's source, refreshes the pivot table and saves an .xlsx copy (<case>.after.xlsx)",
    ]
    return apply_job.read(SUITE, "capture/pivot_combos.py", method, job, result, _steps(),
                          pivot_refresh.records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_combos.tsv``, from the kept Windows copies."""
    method = (
        "each case's copy kept from the Windows job (tests/files/pivot_combos/<case>.before.xlsx) "
        "opened, the changed source copied over the pivot's source and the pivot table "
        "refreshed through AppleScript (copy range, refresh table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(
        SUITE, "capture/pivot_combos.py", list(CASES),
        lambda case: (FILES / f"{case}.before.xlsx").read_bytes(), lambda _: REF, method,
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
