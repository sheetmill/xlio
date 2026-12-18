"""What Excel writes of a pivot chart when its table is renamed, moved or copied, or the chart is.

    uv run python -m capture.pivot_chart_moved write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_chart_moved read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_chart_moved mac                      # <suite>.tsv

The bases are ``pivot_chart_unlink``'s as Excel for Windows saved them: table ``PT`` on sheet
``Pivot`` (``saved``: ``A3:E8``, three series; ``nested``: ``A3:B12``, two levels of categories),
and two pivot charts of it, one on ``Pivot`` (over ``H14:N28``) and one on ``Next`` (over
``J14:P28``). Each case (``CASES``) opens a base, runs its steps and saves an ``.xlsx`` copy: the
table renamed (on Windows in the PivotTable Options dialog, by keys: Shift+F10, O, Alt+N; on the
Mac ``set name of pivot table``); its range cut and pasted on its sheet, on another, on one whose
name is quoted (``rename_sheet`` first); a refresh after either; a block holding a chart, or the
table and a chart, copied or cut; and a sheet copied, the table's with a chart or the other chart's
(``copy_sheet``; ``copy worksheet``). Recorded per case as for ``pivot_chart_unlink``: the parts,
the drawings and each chart part whole. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, cli, pivot_chart_unlink, pivot_totals
from capture.text_entry import _quoted

SUITE = "pivot_chart_moved"
Step = tuple[str, str, str]  # what, on what, to what
_TABLE, _NESTED = "Pivot!A3:E8", "Pivot!A3:B12"
_CHART, _OTHER = "Pivot!G13:P30", "Next!I13:R30"  # a block around each chart
_BOTH = "Pivot!A1:P30"
_SPACED = "My 'D' 1"
# case: its base, the sheet active as the workbook opens, its steps
CASES: dict[str, tuple[str, str, list[Step]]] = {
    "none": ("saved", "Data", []),
    "rename": ("saved", "Data", [("rename", "Pivot!A5", "Renamed")]),
    "rename_nested": ("nested", "Data", [("rename", "Pivot!A5", "Renamed")]),
    "rename_spaced": ("saved", "Data", [("rename", "Pivot!A5", "My 'PT' 1")]),
    "rename_refresh": (
        "saved",
        "Data",
        [("rename", "Pivot!A5", "Renamed"), ("refresh", "Pivot", "Renamed")],
    ),
    "refresh": ("saved", "Data", [("refresh", "Pivot", "PT")]),
    "move_within": ("saved", "Data", [("cut", _TABLE, "Pivot!A20")]),
    "move_next": ("saved", "Data", [("cut", _TABLE, "Next!A3")]),
    "move_next_active": ("saved", "Pivot", [("cut", _TABLE, "Next!A3")]),
    "move_data": ("saved", "Data", [("cut", _TABLE, "Data!M3")]),
    "move_nested": ("nested", "Data", [("cut", _NESTED, "Next!A3")]),
    "move_spaced": (
        "saved",
        "Data",
        [("rename_sheet", "Next", _SPACED), ("cut", _TABLE, f"{_SPACED}!A3")],
    ),
    "move_refresh": (
        "saved",
        "Data",
        [("cut", _TABLE, "Next!A3"), ("refresh", "Next", "PT")],
    ),
    "move_rename": (
        "saved",
        "Data",
        [("cut", _TABLE, "Next!A3"), ("rename", "Next!A5", "Renamed")],
    ),
    "copy_chart": ("saved", "Data", [("copy", _CHART, "Pivot!G40")]),
    "copy_chart_across": ("saved", "Data", [("copy", _CHART, "Data!M3")]),
    "copy_other_across": ("saved", "Data", [("copy", _OTHER, "Data!M3")]),
    "copy_table": ("saved", "Data", [("copy", _TABLE, "Data!M3")]),
    "copy_both": ("saved", "Data", [("copy", _BOTH, "Pivot!A50")]),
    "copy_both_across": ("saved", "Data", [("copy", _BOTH, "Data!M3")]),
    "copy_both_nested": ("nested", "Data", [("copy", _BOTH, "Data!M3")]),
    "cut_chart_across": ("saved", "Data", [("cut", _CHART, "Data!M3")]),
    "cut_both_across": ("saved", "Data", [("cut", _BOTH, "Data!M3")]),
    "sheet_table": ("saved", "Data", [("copy_sheet", "Pivot", "Pivot")]),
    "sheet_table_nested": ("nested", "Data", [("copy_sheet", "Pivot", "Pivot")]),
    "sheet_chart": ("saved", "Data", [("copy_sheet", "Next", "Pivot")]),
}


def _windows(step: Step) -> dict[str, object]:
    what, on, to = step
    if what in ("cut", "copy"):
        sheet, _, cell = to.rpartition("!")
        place = f"'{sheet.replace(chr(39), chr(39) * 2)}'!{cell}" if sheet == _SPACED else to
        return {"op": f"{what}_range", "range": on, "destination": place}
    if what == "copy_sheet":
        return {"op": "copy_sheet", "sheet": on, "after": to}
    if what == "rename_sheet":
        return {"op": "rename_sheet", "sheet": on, "name": to}
    if what == "refresh":
        return {"op": "refresh_pivot", "pivot": to}
    sheet, _, cell = on.rpartition("!")
    wait = {"wait": 1}
    keys = [{"key": "shift_f10"}, wait, "o", {"wait": 2}, {"picture": "dialog"},
            {"chord": ["alt", "n"]}, wait, {"chord": ["ctrl", "a"]}, to, wait, {"picture": "name"},
            {"key": "enter"}, wait]  # fmt: skip
    return {"op": "press_keys", "sheet": sheet, "select": cell, "keys": keys}


def _script(step: Step) -> str:
    """The step's AppleScript on the workbook ``wb``."""

    def place(at: str) -> tuple[str, str]:
        sheet, _, cell = at.rpartition("!")
        return f"(range {_quoted(cell)} of worksheet {_quoted(sheet)} of wb)", sheet

    what, on, to = step
    if what == "rename_sheet":
        return f"set name of worksheet {_quoted(on)} of wb to {_quoted(to)}\n"
    if what == "copy_sheet":
        return (f"copy worksheet (worksheet {_quoted(on)} of wb) "
                f"after (worksheet {_quoted(to)} of wb)\n")  # fmt: skip
    if what == "refresh":
        return f"refresh table (pivot table {_quoted(to)} of worksheet {_quoted(on)} of wb)\n"
    if what == "rename":
        sheet = _quoted(place(on)[1])
        return f'set name of pivot table "PT" of worksheet {sheet} of wb to {_quoted(to)}\n'
    (source, _), (target, sheet) = place(on), place(to)
    if what == "copy":
        return f"copy range {source} destination {target}\n"
    return (f"cut range {source}\npaste worksheet (worksheet {_quoted(sheet)} of wb) "
            f"destination {target}\n")  # fmt: skip


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [_windows(s) for s in steps] for case, (_, _, steps) in CASES.items()}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: rename, move or copy a pivot table that has pivot charts, or copy a pivot chart "
        "with its block or sheet, and save an .xlsx copy"
    )
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    paths = {}
    for k, (case, (name, active, _)) in enumerate(CASES.items()):
        paths[case] = folder / f"{case}.xlsx"
        paths[case].write_bytes(pivot_chart_unlink.base(name, apply_job._name(k), active))
    return apply_job.write(job_id, out, purpose, _steps(), paths)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_chart_moved.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (a table and two pivot",
        "  charts of it, as Excel saved them: capture/pivot_chart_moved.py), renames the table in",
        "  its options dialog by keys, cuts or copies a block through the object model (Range.Cut",
        "  and Range.Copy with a destination) or copies a sheet, and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_chart_moved.py", method, job, result, _steps(),
                          pivot_chart_unlink.records, refusals=True)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_chart_moved.tsv``."""
    method = (
        "each case's base (a table and two pivot charts of it, as Excel for Windows saved them: "
        "capture/pivot_chart_moved.py) opened, the table renamed (set name of pivot table), a "
        "block cut (cut range, then paste worksheet) or copied (copy range, with a destination), "
        "or a sheet copied (copy worksheet) through AppleScript, and an .xlsx copy saved"
    )
    cases = list(CASES)
    return pivot_totals.mac_refreshes(
        SUITE,
        "capture/pivot_chart_moved.py",
        cases,
        lambda case: pivot_chart_unlink.base(
            CASES[case][0], f"xlio_{SUITE}_in{cases.index(case)}.xlsx", CASES[case][1]
        ),
        lambda _: None,
        method,
        pivot_chart_unlink.records,
        body=lambda case: "".join(_script(s) for s in CASES[case][2]),
    )


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
