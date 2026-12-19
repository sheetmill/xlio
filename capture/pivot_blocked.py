"""What Excel does, its alerts on, where filled cells keep a pivot table from being drawn.

    uv run python -m capture.pivot_blocked write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_blocked read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_blocked mac                      # <suite>.tsv

On the Mac, a person's route (System Events needs Accessibility), to see whether Excel asks before
it touches the cells: ``refresh``, the table of ``tests/files/pivot_spill/corner.before.xlsx``
grown by its changed source over a filled cell, refreshed by Data > Refresh; ``change``, Year
ticked in the PivotTable Fields pane of ``tests/files/pivot_field_moves/beside.xlsx``, which puts
it on the rows and needs the filled cell below the table. Through AppleScript, its alerts on too:
``push``, a cell filled under the table of ``pivot_field_moves/high.xlsx``, which starts in row 1,
and Year made a page field, which pushes it down over the cell; ``push_free``, the same with no
cell there. On Windows, a person's keys with Excel's alerts on (``press_keys`` with ``alerts``, an
operation listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md):
``refresh``, the same table refreshed by its menu, and
``refresh_ribbon``, by the ribbon's Refresh; ``expand``, the collapsed item of a table of capture
``pivot_options`` expanded (Data > Show Detail), which needs a filled cell below; and the same
with no cell there (``refresh_free``, ``expand_free``). No key answers a question: one left open
at the end is declined. Recorded are the windows Excel opened, each with its texts and buttons
(``shown``; empty: none), then the parts and the cells.

On the Mac, recorded per case: every window and sheet Excel shows with its texts and buttons
(``shown``; none but the workbook's: it asked nothing), then as ``capture/pivot_field_moves.py``
records its own: the parts and the cells.
"""

from __future__ import annotations

import datetime
import json
import subprocess
from pathlib import Path

from capture import apply_job, cli, pivot_collapsed_formats, pivot_options
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.pivot_field_moves import records
from capture.probe import CAPTURES, CONTAINER, excel_version

SUITE = "pivot_blocked"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files"
_EXCEL = 'tell application "Microsoft Excel"\n{}\nend tell'
_KEYS = 'tell application "System Events" to tell process "Microsoft Excel"\n{}\nend tell'
_REFRESH = _KEYS.format(
    'set frontmost to true\nclick menu item "Refresh" of menu 1 of menu bar item "Data" of menu '
    "bar 1"
)
# the pane's rows are found by walking it: `entire contents` gives none
_TICK = """on tick(e, depth)
tell application "System Events"
repeat with f in (UI elements of e)
if (role of f as text) is "AXCheckBox" then
if (name of f as text) is "Year" then
click f
return true
end if
else if depth < 12 then
if my tick(f, depth + 1) then return true
end if
end repeat
end tell
return false
end tick
tell application "System Events" to tell process "Microsoft Excel"
set frontmost to true
set pane to last UI element of (UI element 1 of window 1)
end tell
if not (my tick(pane, 0)) then error "no check box Year in the PivotTable Fields pane"
"""
_PAGE = _EXCEL.format(
    'set pivot field orientation of pivot field "Year" of pivot table "PT" of worksheet "Pivot" of '
    "active workbook to orient as page field"
)
_FILL = 'set value of range "{}" of worksheet "Pivot" of active workbook to "filled"'
_COPY = ('copy range used range of worksheet "Next" of active workbook destination range "A1" of '
         'worksheet "Data" of active workbook')  # fmt: skip
# case: (its workbook, what is done with the alerts off, what is done with them on)
CASES: dict[str, tuple[str, str, str]] = {
    "refresh": ("pivot_spill/corner.before", _COPY, _REFRESH),
    "change": ("pivot_field_moves/beside", "", _TICK),
    "push": ("pivot_field_moves/high", _FILL.format("A15"), _PAGE),
    "push_free": ("pivot_field_moves/high", "", _PAGE),
}
_SHOWN = _KEYS.format("""set out to ""
repeat with w in windows
set out to out & "window " & (name of w as text) & "; "
repeat with k in (sheets of w)
repeat with e in (static texts of k)
set out to out & "text " & (value of e as text) & "; "
end repeat
repeat with e in (buttons of k)
set out to out & "button " & (name of e as text) & "; "
end repeat
end repeat
end repeat
return out""")


def _osascript(script: str, limit: int = 180) -> str:
    done = subprocess.run(["osascript", "-"], input=script, capture_output=True, text=True,
                          timeout=limit)  # fmt: skip
    if done.returncode:
        raise RuntimeError(_one_line(done.stderr))
    return _one_line(done.stdout.strip())


def mac() -> Path:
    """The capture, ``tests/captures/pivot_blocked.tsv``, in Excel for Mac."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, (base, before, act)) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_{SUITE}_in{k}.xlsx", CONTAINER / f"xlio_{SUITE}_out{k}.xlsx"
        src.write_bytes((FILES / f"{base}.xlsx").read_bytes())
        out.unlink(missing_ok=True)
        try:
            _osascript(_EXCEL.format(
                f'set display alerts to false\nopen workbook workbook file name "{src}"\n{before}\n'
                'activate\nselect worksheet "Pivot" of active workbook\n'
                'select range "A6" of worksheet "Pivot" of active workbook\n'
                "set display alerts to true"))  # fmt: skip
            _osascript("delay 1\n" + act + "\ndelay 3")
            lines.append("\t".join([case, "shown", "", _osascript(_SHOWN)]))
            _osascript(_EXCEL.format(
                "set display alerts to false\nsave workbook as active workbook filename "
                f'"{out}" file format workbook normal file format'))  # fmt: skip
            lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
        except (RuntimeError, subprocess.TimeoutExpired) as exc:
            lines.append("\t".join([case, "refused", "", _one_line(str(exc))[:200]]))
        finally:
            _osascript(_EXCEL.format("set display alerts to false\nclose every workbook saving no\n"
                                     "set display alerts to true"))  # fmt: skip
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
    head = [
        f"# suite: {SUITE} (capture/pivot_blocked.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's workbook opened, the table",
        "#   refreshed or changed with the alerts on",
        "#   (by the menu and the field pane through System Events, or through AppleScript), what",
        "#   Excel shows recorded, and an .xlsx copy saved",
        "case\tkind\tindex\txml",
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, [*head, *lines])
    return path


_WAIT = {"wait": 2}
_ALERTED = {"op": "press_keys", "sheet": "Pivot", "select": "A5", "alerts": True}
_MENU = {**_ALERTED, "keys": [{"key": "shift_f10"}, _WAIT, "r", {"wait": 4}]}
_RIBBON = {**_ALERTED, "keys": [{"key": "alt"}, _WAIT, "j", _WAIT, "t", _WAIT, "f", _WAIT, "r",
                                {"wait": 4}]}  # fmt: skip
_EXPAND = {**_ALERTED, "keys": [{"key": "alt"}, _WAIT, "a", _WAIT, "j", {"wait": 4}]}
_NEXT = {"op": "copy_range", "range": "Next!A1:D16", "destination": "Data!A1"}
_DRAWN = {"op": "refresh_pivot", "pivot": "PT"}  # the collapsed item's rows gone


def _fill(ref: str, value: str | None) -> dict[str, object]:
    return {"op": "write", "range": f"Pivot!{ref}", "values": [[value]]}


# case: (its workbook, the steps): the cell in the way E9 of one, filled there, A18 of the other
WINDOWS: dict[str, tuple[str, list[dict[str, object]]]] = {
    "refresh": ("spill", [_NEXT, _MENU]),
    "refresh_free": ("spill", [_fill("E9", None), _NEXT, _MENU]),
    "refresh_ribbon": ("spill", [_NEXT, _RIBBON]),
    "expand": ("collapsed", [_DRAWN, _fill("A18", "filled"), _EXPAND]),
    "expand_free": ("collapsed", [_DRAWN, _EXPAND]),
}


def _bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    spill = (FILES / "pivot_spill" / "corner.before.xlsx").read_bytes()
    collapsed = pivot_collapsed_formats._collapsed((pivot_options.FILES / "r1.xlsx").read_bytes())
    out = {}
    for case, (name, _) in WINDOWS.items():
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        out[case].write_bytes(spill if name == "spill" else collapsed)
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: steps for case, (_, steps) in WINDOWS.items()}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, refresh its pivot table or expand an item by keys with the "
        "alerts on, where a filled cell is in the way or none, and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), _bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_blocked.tsv`` and its job."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    shown = {}
    for case, workbook in zip(WINDOWS, outcome["workbooks"], strict=True):
        (step,) = [x for x in workbook["steps"] if x["op"] == "press_keys"]
        shown[case] = "; ".join(
            _one_line(f"window {b['title']}: {' / '.join(b['texts'])}; buttons "
                      f"{', '.join(b['buttons'])}; left open {bool(b.get('left_open'))}")
            for b in step["result"]["boxes"]
        )  # fmt: skip
    method = [
        "method: the job beside this file opens a copy of each case's workbook, refreshes the",
        "  pivot table or expands its collapsed item by keys with Excel's alerts on (press_keys),",
        "  the windows that open recorded and none answered, and saves an .xlsx copy",
    ]
    return apply_job.read(
        SUITE, "capture/pivot_blocked.py", method, job, result, _steps(), records,
        case_records=lambda case, data: [["shown", "", shown[case]], *records(data)],
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
