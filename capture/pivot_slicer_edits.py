"""What Excel writes when slicers and timelines are added, removed, connected and disconnected.

    uv run python -m capture.pivot_slicer_edits write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_slicer_edits read JOB_DIR RESULT_DIR  # windows/<suite>.tsv

Two kinds of case, each the workbook before one edit and after it, with no refresh between. The
cases that add start from a pivot table the job builds (``pivot_table``, as
``capture/pivot_slicers.py`` builds its own), save a copy (kept stripped as
``tests/files/pivot_slicer_edits/<case>.before.xlsx``) and add a slicer or a timeline through the
object model (``slicer``, ``timeline``). The others start from a copy ``pivot_slicers`` kept, and
do what a person does (``press_keys``): the slicer is selected (Ctrl+Alt+5, the sheet's first
object), then deleted (Delete), or its Report Connections opened from its menu (Shift+F10, I) and
the first or the second table there ticked or unticked (Space) and the dialog accepted.
Operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md.
Windows only: Excel for Mac's AppleScript adds no slicer and reaches none.
Recorded per case: the pivot, slicer, timeline and drawing parts by name, the workbook's defined
names and extensions, each sheet's extensions, and the cells of the sheets whose names start with
``Pivot``.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_refresh
from capture import pivot_slicers as slicers
from capture.clear_ops import _one_line
from capture.fixtures import strip
from capture.pivot_load import anonymous
from capture.pivot_refresh import D

SUITE = "pivot_slicer_edits"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
Step = dict[str, Any]
_slicer, _select, _timeline = slicers._slicer, slicers._select, slicers._timeline
_PAUSE = {"wait": 1.5}


def _keys(*keys: Any, sheet: str = "Pivot") -> Step:
    """The sheet's first object selected, then the keys."""
    start = [{"chord": ["ctrl", "alt", "5"]}, _PAUSE]
    return {"op": "press_keys", "sheet": sheet, "select": f"{sheet}!E1", "keys": [*start, *keys]}


_DELETE = _keys({"key": "delete"}, _PAUSE)


def _toggle(*places: int) -> Step:
    """Report Connections: the tables at ``places`` ticked or unticked, from 0 in its order."""
    keys: list[Any] = [{"key": "shift_f10"}, _PAUSE, "i", _PAUSE, _PAUSE]
    at = 0
    for place in places:
        keys += [{"key": "down"}] * (place - at) + [_PAUSE, {"key": "space"}, _PAUSE]
        at = place
    return _keys(*keys, {"key": "enter"}, _PAUSE)


NAMES: list[list[Any]] = [
    ["Unit Price", "Région", "2nd-half", "A.b_c", "Date", "Amount"],
    [2.5, "Été", "x", True, D(2024, 3, 5), 11],
    [10, "Sud", None, False, D(2024, 1, 20), 12],
    [2.5, "Nord", "y", None, D(2024, 7, 1), 13],
]
"""A source whose headers are no names of a cell range's kind."""

# cases that add: what is built, what is done before the copy is kept, and the edit
ADDED: dict[str, dict[str, Any]] = {
    "add_rows": {"rows": ["Region"], "edit": [_slicer("Region")]},
    "add_off": {"rows": ["Region"], "edit": [_slicer("Product")]},
    "add_number": {"rows": ["Region"], "edit": [_slicer("Code")]},
    "add_date": {"rows": ["Region"], "edit": [_slicer("Date")]},
    "add_again": {"rows": ["Region"], "first": [_slicer("Region"), _select("Region", "East")],
                  "edit": [_slicer("Region")]},
    "add_beside_choice": {"rows": ["Region"],
                          "first": [_slicer("Region"), _select("Region", "East")],
                          "edit": [_slicer("Product")]},
    # the field's own items hidden (a slicer's choice, the slicer deleted)
    "add_hidden": {"rows": ["Region"],
                   "first": [_slicer("Region"), _select("Region", "East", "West"), _DELETE],
                   "edit": [_slicer("Region")]},
    "add_page_chosen": {"rows": ["Region"], "filters": ["Product"], "first": [slicers._PAGE],
                        "edit": [_slicer("Product")]},
    "add_elsewhere": {"rows": ["Region"], "edit": [_slicer("Region", "Data")]},
    "add_shared": {"rows": ["Region"], "first": [slicers._COPY], "edit": [_slicer("Product")]},
    "add_names": {"rows": ["Région"], "data": {"before": NAMES, "after": NAMES, "cells": {}},
                  "edit": [_slicer(n) for n in NAMES[0][:4]]},
    "add_timeline": {"rows": ["Region"], "edit": [_timeline(None)]},
    "add_timeline_chosen": {"rows": ["Region"], "edit": [_timeline()]},
    "add_timeline_rows": {"rows": ["Date"], "edit": [_timeline()]},
    "add_timeline_beside": {"rows": ["Region"], "first": [_slicer("Region")],
                            "edit": [_timeline(None)]},
}  # fmt: skip
# the others: the kept copy of pivot_slicers they start from, and the keys
PRESSED: dict[str, tuple[str, Step]] = {
    "remove": ("two_of_four", _DELETE),
    "remove_off": ("off_axis_gone", _DELETE),
    "remove_page": ("page", _DELETE),
    "remove_page_one": ("page_one", _DELETE),
    "remove_one_of_two": ("two_slicers", _DELETE),
    "remove_timeline": ("timeline_page", _DELETE),
    "remove_timeline_rows": ("timeline_rows", _DELETE),
    "connect": ("beside", _toggle(1)),
    "connect_other": ("copied", _toggle(1)),
    "move": ("beside", _toggle(0, 1)),
    "disconnect": ("two_of_four", _toggle(0)),
    "disconnect_off": ("off_axis_gone", _toggle(0)),
    "disconnect_page": ("page", _toggle(0)),
    "disconnect_timeline": ("timeline_page", _toggle(0)),
    "disconnect_timeline_rows": ("timeline_rows", _toggle(0)),
    "connect_timeline": ("timeline_beside", _toggle(1)),
}
CASES = [*ADDED, *PRESSED]


def before(case: str) -> bytes:
    """The workbook the edit starts from."""
    if case in ADDED:
        return (FILES / f"{case}.before.xlsx").read_bytes()
    return (slicers.FILES / f"{PRESSED[case][0]}.before.xlsx").read_bytes()


def _extensions(name: str, text: str) -> list[list[str]]:
    """A workbook's or a sheet's part of what the edit changes."""
    out = []
    if name == "xl/workbook.xml":
        names = re.search(r"<definedNames>.*?</definedNames>", text, re.S)
        out.append(["names", name, _one_line(names[0]) if names else ""])
    found = re.search(r"<extLst>.*</extLst>", text, re.S)
    if found is not None or out:
        out.append(["extensions", name, _one_line(found[0]) if found else ""])
    return out


def records(data: bytes) -> list[list[str]]:
    """``capture/pivot_slicers.py``'s records, the drawings, and the lists of the parts."""
    out = slicers.records(data)
    with zipfile.ZipFile(io.BytesIO(anonymous(data))) as z:
        for name in sorted(z.namelist()):
            if re.fullmatch(r"xl/drawings/drawing\d+\.xml", name):
                out.append(["part", name, _one_line(z.read(name).decode())])
            elif name == "xl/workbook.xml" or re.fullmatch(r"xl/worksheets/\w+\.xml", name):
                out += _extensions(name, z.read(name).decode())
            elif name == "[Content_Types].xml" or name.endswith(".rels"):
                out.append(["package", name, _one_line(z.read(name).decode())])
    return out


def _steps() -> dict[str, list[Step]]:
    out: dict[str, list[Step]] = {}
    for k, (name, case) in enumerate(ADDED.items()):
        data = (case.get("data") or slicers._DATA)["before"]
        build: Step = {
            "op": "pivot_table", "source": f"Data!{pivot_refresh._ref(data)}",
            "destination": "Pivot!A3", "name": "PT",
            "values": [{"field": "Amount", "function": "sum"}],
        }  # fmt: skip
        build |= {axis: case[axis] for axis in ("rows", "columns", "filters") if axis in case}
        kept = {"op": "save_as", "name": f"case{k:02d}.before.xlsx", "format": "xlsx"}
        out[name] = [build, *case.get("first", []), kept, *case["edit"]]
    return out | {name: [keys] for name, (_, keys) in PRESSED.items()}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, build a pivot table and add a slicer or a timeline to it, or "
        "press the keys that delete a slicer or change its Report Connections, and save an .xlsx "
        "copy"
    )
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True)
    bases = {name: folder / f"{name}.xlsx" for name in CASES}
    for name, path in bases.items():
        if name in ADDED:
            pivot_refresh._book(path, ADDED[name].get("data") or slicers._DATA)
        else:
            path.write_bytes(before(name))
    return apply_job.write(job_id, out, purpose, _steps(), bases)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_slicer_edits.tsv``, its job, and the kept builds."""
    FILES.mkdir(parents=True, exist_ok=True)
    for k, name in enumerate(ADDED):
        path = result / "artifacts" / f"case{k:02d}.before.xlsx"
        if path.exists():
            (FILES / f"{name}.before.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of each case's base. The add_ cases' is",
        "  built by capture/pivot_slicer_edits.py: the job builds the pivot table, saves a copy",
        "  (kept stripped as tests/files/pivot_slicer_edits/<case>.before.xlsx) and adds a slicer",
        "  or a timeline (slicer, timeline). The others' is a copy kept in",
        "  tests/files/pivot_slicers, its slicer deleted or its Report Connections changed by key",
        "  presses (press_keys). Each is saved as an .xlsx copy, not refreshed",
    ]
    return apply_job.read(SUITE, "capture/pivot_slicer_edits.py", method, job, result, _steps(),
                          records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
