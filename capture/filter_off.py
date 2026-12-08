"""What Excel writes when a sheet's AutoFilter is removed, and for a filter of blanks alone.

    uv run python -m capture.filter_off write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.filter_off read JOB_DIR RESULT_DIR  # windows/filter_off.tsv
    uv run python -m capture.filter_off mac                      # filter_off.tsv

The base (XlsxWriter's, sheet ``Data``, the list A1:C7 of ``capture/filter_sort.py`` with C5
empty) takes a filter and, in the removal cases, has it removed: by the object model (Windows:
the job format's ``autofilter`` with ``remove``, ``AutoFilterMode = False``; the Mac:
AppleScript's ``autofilter range`` without criteria, which turns the drop-downs off) and by
keys (Windows: Ctrl+Shift+L through the job format's ``press_keys``; the Mac: Command+Shift+F
through System Events, Excel frontmost), operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md.
The blank case filters the third column for blanks alone (``criteria1`` ``=``). Recorded per
case, as ``capture/filter_sort.py`` records them: the sheet's ``autoFilter`` and ``sortState``,
the workbook's ``_xlnm._FilterDatabase`` and the rows hidden.
"""

from __future__ import annotations

import datetime
from pathlib import Path

from capture import apply_job, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.filter_sort import LIST, records
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _osascript, _quoted, _stopped

SUITE = "filter_off"
ROWS = [["Name", "Qty", "Grade"], ["b", 5, "Low"], ["a", 12, "High"], ["c", 1, "Medium"],
        ["d", 8, None], ["e", 3, "High"], ["f", 20, "Medium"]]  # fmt: skip
_ON = {"op": "autofilter", "range": LIST, "field": 2, "operator": "and", "criteria1": ">2"}
_KEYS = {"op": "press_keys", "sheet": "Data", "select": "Data!A1",
         "keys": [{"chord": ["ctrl", "shift", "l"]}, {"wait": 2}]}  # fmt: skip
_MAC_ON = 'autofilter range r field 2 criteria1 ">2"'
# case -> (Windows steps, Mac AppleScript statements on the list ``r``, Mac keys afterwards)
CASES: dict[str, tuple[list[dict[str, object]], list[str], bool]] = {
    "removed by object": ([_ON, {"op": "autofilter", "range": LIST, "remove": True}],
                          [_MAC_ON, "autofilter range r"], False),
    "removed by keys": ([_ON, _KEYS], [_MAC_ON], True),
    "drop-downs removed by keys": ([{"op": "autofilter", "range": LIST}, _KEYS],
                                   ["autofilter range r"], True),
    "blanks": ([{"op": "autofilter", "range": LIST, "field": 3, "operator": "and",
                 "criteria1": "="}], ['autofilter range r field 3 criteria1 "="'], False),
}  # fmt: skip


def _book(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    for r, row in enumerate(ROWS):
        for c, value in enumerate(row):
            if value is not None:
                ws.write(r, c, value)
    wb.close()


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / "filter_off_base.xlsx"
    _book(path)
    return dict.fromkeys(CASES, path)


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: steps for case, (steps, _, _) in CASES.items()}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, filter a list and remove the filter by the object model or "
        "by keys, or filter blanks alone, and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/filter_off.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of the base (built by",
        "  capture/filter_off.py), filters the list and removes the filter (autofilter,",
        "  press_keys) or filters blanks alone, and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/filter_off.py", method, job, result, _steps(), records)


def _toggle() -> str:
    """Data > Filter by Command+Shift+F; why the run must stop, or ``""``."""
    _osascript('tell application "Microsoft Excel"\nactivate\n'
               'select range "A1" of active sheet\nend tell\ndelay 0.5')  # fmt: skip
    if why := _stopped():
        return why
    done = _osascript('tell application "System Events" to keystroke "f" using '
                      "{command down, shift down}\ndelay 2")  # fmt: skip
    return _one_line(done.stderr) if done.returncode else ""


def mac() -> Path:
    """The Mac capture: ``tests/captures/filter_off.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built = bases(CONTAINER / "filter_off_bases")
    lines = []
    for k, (case, (_, statements, keys)) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_off_in{k}.xlsx", CONTAINER / f"xlio_off_out{k}.xlsx"
        src.write_bytes(built[case].read_bytes())
        out.unlink(missing_ok=True)
        a, b = _quoted(src.name), _quoted(out.name)
        try:
            body = "\n".join(statements)
            scripts = [
                'tell application "Microsoft Excel"\nset display alerts to false\n'
                f"open workbook workbook file name {_quoted(str(src))}\n"
                'activate object worksheet "Data" of active workbook\nend tell\ndelay 1',
                'tell application "Microsoft Excel"\nset r to range "A1:C7" of worksheet "Data" '
                f"of active workbook\n{body}\nend tell",
            ]
            why = ""
            for script in scripts:
                done = _osascript(script)
                if done.returncode:
                    why = _one_line(done.stderr)
                    break
            if not why and keys:
                why = _toggle()
            if not why:
                saved = _osascript('tell application "Microsoft Excel" to save workbook as active '
                                   f"workbook filename {_quoted(str(out))} file format workbook "
                                   "normal file format")  # fmt: skip
                why = _one_line(saved.stderr) if saved.returncode else ""
            if why or not out.exists():
                lines.append("\t".join([case, "refused", "", (why or "no copy")[:300]]))
            else:
                lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
        finally:
            _osascript('tell application "Microsoft Excel"\n'
                       f"if exists workbook {a} then close workbook {a} saving no\n"
                       f"if exists workbook {b} then close workbook {b} saving no\n"
                       "set display alerts to true\nend tell")  # fmt: skip
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    head = [
        f"# suite: {SUITE} (capture/filter_off.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: the base built by capture/filter_off.py, "
        "the list filtered through AppleScript (autofilter range) and the filter removed "
        "through AppleScript or by Command+Shift+F (System Events), and an .xlsx copy saved",
        "\t".join(apply_job.COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
