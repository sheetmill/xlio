"""What Excel does with conditional formats on and over a pivot table in rarer changes.

    uv run python -m capture.pivot_conditions_more write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_conditions_more read JOB_DIR RESULT_DIR  # windows/<suite>.tsv

From the table ``one`` of capture ``pivot_conditions`` (``tests/files/pivot_conditions/one.xlsx``,
12 rules made in Excel's dialog): a cache that keeps no items gone from its source, refreshed over
the shrunk source and then the first one; a text in the way of the grown table, then cleared; a
table that does not keep its formats on a refresh; a source field the rules name renamed, and one
they do not; a field moved to the report filters, an item of it chosen; the table moved to a sheet
with a rule of its own; the table's range cleared, some of its rules on no cells. And from the
table ``high`` of capture ``pivot_field_moves``, which has no rules on its fields: one over its
labels and values, refreshed. A copy is saved after each step, and recorded as
``capture/pivot_conditions.py`` records its own.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture import pivot_conditions as conditions
from capture import pivot_field_moves as moves
from capture.pivot_conditions import GROWN, SAME, SHRUNK, _cut
from capture.pivot_field_moves import Step, _settings, _text, _to

SUITE = "pivot_conditions_more"


def _cleared(cells: str) -> Step:
    return {"op": "clear", "range": f"Pivot!{cells}", "what": "all"}


def _over(cells: str) -> Step:
    return {"op": "add_conditional_format", "range": cells, "type": "cell_value",
            "operator": "greater", "formula1": "5", "format": {"font": {"bold": True}}}  # fmt: skip


def _header(cell: str, text: str) -> list[Step]:
    return [{"op": "set_text", "range": f"Data!{cell}", "text": [[text]]}, *SAME]


# case: (its base, the change made to the part before the job, the steps, a copy saved after each)
CASES: dict[str, tuple[str, tuple[str, bytes, bytes] | None, list[list[Step]]]] = {
    "no_missing": ("one", ("pivotCacheDefinition", b" recordCount=",
                           b' missingItemsLimit="0" recordCount='), [SHRUNK, GROWN]),
    "in_the_way": ("one", None, [[_text("E8", "in the way"), *GROWN], [_cleared("E8"), *SAME]]),
    "not_kept": ("one", ("pivotTable1", b' name="PT"', b' preserveFormatting="0" name="PT"'),
                 [SAME]),
    "renamed": ("one", None, [_header("B1", "Kind"), [_to("Kind", "rows", 2)]]),
    "renamed_other": ("one", None, [_header("E1", "Bulk")]),
    "renamed_value": ("two", None, [_header("F1", "Total")]),
    "filter_chosen": ("one", None, [[_to("Product", "filters")], [
        _settings({"field": "Product", "current_page": "Apple"})], [_to("Product", "rows", 2)]]),
    "moved_over_rules": ("one", None, [[_over("Next!A2:A5"), _cut("A3:D17", "Next!L3")]]),
    "cleared": ("one", None, [SHRUNK, [_cleared("A3:C11")]]),
    "plain": ("high", None, [[_over("Pivot!A2:D6")], SAME, [_to("Product", "columns")]]),
}  # fmt: skip


def _base(case: str) -> bytes:
    name, change, _ = CASES[case]
    path = (moves.FILES if name == "high" else conditions.FILES) / f"{name}.xlsx"
    if change is None:
        return path.read_bytes()
    part, old, new = change
    out = io.BytesIO()
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.search(rf"/{part}\d*\.xml$", info.filename):
                assert body.count(old) == 1
                body = body.replace(old, new)
            dst.writestr(info, body)
    return out.getvalue()


def _copy(k: int, n: int) -> str:
    return f"case{k:02d}.{n}.xlsx"


def _steps() -> dict[str, list[Step]]:
    out: dict[str, list[Step]] = {}
    for k, (case, (_, _, steps)) in enumerate(CASES.items()):
        every: list[Step] = []
        for n, step in enumerate(steps, 1):
            every += [*step, {"op": "save_as", "name": _copy(k, n), "format": "xlsx"}]
        out[case] = every
    return out


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a pivot table with conditional formats on its fields or over its cells, "
        "refresh it over a changed source, move a field, move or clear the table, saving a copy "
        "after each"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_conditions_more.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of the case's table (tests/files/",
        "  pivot_conditions/ or pivot_field_moves/, changed where capture/",
        "  pivot_conditions_more.py says), takes the case's steps and saves an .xlsx copy after",
        "  each, recorded with the step's number before the kind",
    ]
    numbers = {case: k for k, case in enumerate(CASES)}

    def every(case: str, _: bytes) -> list[list[str]]:
        out = []
        for n in range(1, len(CASES[case][2]) + 1):
            copy = (result / "artifacts" / _copy(numbers[case], n)).read_bytes()
            out += [[f"{n}:{row[0]}", *row[1:]] for row in conditions.records(copy)]
        return out

    return apply_job.read(SUITE, "capture/pivot_conditions_more.py", method, job, result, _steps(),
                          conditions.records, case_records=every)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
