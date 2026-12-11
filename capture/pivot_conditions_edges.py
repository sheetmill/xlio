"""What Excel does with conditional formats partly on a moved pivot table, or on one not drawn.

    uv run python -m capture.pivot_conditions_edges write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_conditions_edges read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_conditions_edges mac                      # <suite>.tsv, no room

``MOVES``: rules laid by the object model over cells partly a pivot table's (``_AROUND``: past its
right side, past its bottom, over the whole of it and more, over its labels and cells above it; a
data bar too), or on the cells it goes to, whole and in part; then the table cut and pasted
elsewhere on its sheet, over part of its own old place, and to another sheet. The tables are
``one`` and ``page`` of capture ``pivot_conditions`` and ``high`` of ``pivot_field_moves``, which
has no rules on its fields. ``NO_ROOM``: each table of capture ``pivot_conditions``, its rules
made in Excel's dialog, with a text in a cell the grown source needs (written by xlio), refreshed
over that source, where Excel writes ``#SPILL!`` in one cell; refreshed again as it is; then the
text cleared and the table refreshed. A copy is saved after the rules are laid and after each
step, and recorded as ``capture/pivot_conditions.py`` records its own.
"""

from __future__ import annotations

import io
from pathlib import Path

from capture import apply_job, cli, pivot_totals
from capture import pivot_conditions as conditions
from capture import pivot_field_moves as moves
from capture.pivot_conditions import _RANGE, GROWN, SAME, _cut
from capture.pivot_field_moves import Step

SUITE = "pivot_conditions_edges"


def _than(cells: str, value: int) -> Step:
    """Cells greater than ``value``, which tells the rules apart."""
    return {
        "op": "add_conditional_format", "range": cells, "type": "cell_value",
        "operator": "greater", "formula1": str(value), "format": {"font": {"bold": True}},
    }  # fmt: skip


def _bar(cells: str) -> Step:
    return {
        "op": "add_conditional_format", "range": cells, "type": "data_bar",
        "min": {"type": "auto_min"}, "max": {"type": "auto_max"}, "color": 0xC68E63,
    }  # fmt: skip


def _around(right: str, below: str, whole: str, above: str) -> list[Step]:
    return [_than(right, 1), _than(below, 2), _than(whole, 3), _than(above, 4), _bar(right)]


_ONE = _around("Pivot!C7:F9", "Pivot!A15:B20", "Pivot!A1:G25", "Pivot!A2:A6")
_HIGH = _around("Pivot!B4:D6", "Pivot!A12:B18", "Pivot!A1:E20", "Pivot!A1:A3")
# on the cells the table goes to: partly, whole, and beside them
_UNDER = [("I12:L13", 11), ("H15:I16", 12), ("G10:G30", 13)]
_UNDER_NEXT = [("M5:Q6", 11), ("L8:M9", 12), ("K3:K30", 13)]
# case: (its table, the rules laid, the cells cut, where they go)
MOVES: dict[str, tuple[str, list[Step], str, str]] = {
    "part": ("one", _ONE, "A3:D17", "Pivot!H10"),
    "part_near": ("one", _ONE, "A3:D17", "Pivot!C8"),
    "part_sheet": ("one", _ONE, "A3:D17", "Next!L3"),
    "under": ("one", [_than(f"Pivot!{r}", v) for r, v in _UNDER], "A3:D17", "Pivot!H10"),
    "under_sheet": ("one", [_than(f"Next!{r}", v) for r, v in _UNDER_NEXT], "A3:D17", "Next!L3"),
    "plain_part": ("high", _HIGH, "A1:B14", "Pivot!H10"),
    "plain_part_sheet": ("high", _HIGH, "A1:B14", "Next!L3"),
    "page_part": ("page", [_than("Pivot!A1:C2", 1), _than("Pivot!B1:B5", 2)], "A1:B16",
                  "Pivot!H10"),
}  # fmt: skip
# table: the cell of the grown table the text is in
NO_ROOM = {"one": (8, 5), "two": (10, 8), "values_rows": (10, 5), "tabular": (10, 6),
           "alone": (8, 1), "columns": (7, 9), "deep": (37, 1), "page": (17, 1)}  # fmt: skip
_CLEAR: dict[str, Step] = {
    name: {"op": "clear", "range": f"Pivot!{chr(64 + c)}{r}", "what": "all"}
    for name, (r, c) in NO_ROOM.items()
}
CASES: dict[str, list[list[Step]]] = {
    **{case: [rules, [_cut(cells, to)]] for case, (_, rules, cells, to) in MOVES.items()},
    **{f"room_{name}": [GROWN, SAME, [_CLEAR[name], *SAME]] for name in NO_ROOM},
}


def _base(case: str) -> bytes:
    import xlio.edit

    if case in MOVES:
        name = MOVES[case][0]
        return ((moves.FILES if name == "high" else conditions.FILES) / f"{name}.xlsx").read_bytes()
    name, out = case.removeprefix("room_"), io.BytesIO()
    with xlio.edit.open(conditions.FILES / f"{name}.xlsx") as package:
        package.sheet("Pivot").set(*NO_ROOM[name], "in the way")
        package.save_to(out)
    return out.getvalue()


def _copy(k: int, n: int) -> str:
    return f"case{k:02d}.{n}.xlsx"


def _steps() -> dict[str, list[Step]]:
    out: dict[str, list[Step]] = {}
    for k, (case, steps) in enumerate(CASES.items()):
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
        f"{SUITE}: open a pivot table, lay conditional formats partly over it and cut it to "
        "another place, or refresh one that has no room to be drawn, saving a copy after each step"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_conditions_edges.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of the case's table (tests/files/",
        "  pivot_conditions/ or pivot_field_moves/, with a text in the way where capture/",
        "  pivot_conditions_edges.py says), takes the case's steps and saves an .xlsx copy after",
        "  each, recorded with the step's number before the kind",
    ]
    numbers = {case: k for k, case in enumerate(CASES)}

    def every(case: str, _: bytes) -> list[list[str]]:
        out = []
        for n in range(1, len(CASES[case]) + 1):
            copy = (result / "artifacts" / _copy(numbers[case], n)).read_bytes()
            out += [[f"{n}:{row[0]}", *row[1:]] for row in conditions.records(copy)]
        return out

    return apply_job.read(SUITE, "capture/pivot_conditions_edges.py", method, job, result,
                          _steps(), conditions.records, case_records=every)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_conditions_edges.tsv``, the tables without room."""
    method = (
        "each table of tests/files/pivot_conditions/ with a text in the way opened, the grown "
        "source copied over the pivot's, the pivot table refreshed through AppleScript (copy "
        "range, refresh table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(
        SUITE, "capture/pivot_conditions_edges.py", [c for c in CASES if c not in MOVES], _base,
        lambda _: _RANGE, method, conditions.records, '"PT"',
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "refresh the tables without room in Excel for Mac"),
    })  # fmt: skip
