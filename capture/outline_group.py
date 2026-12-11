"""What Excel writes when Data > Group groups rows or columns and Hide Detail collapses them.

    uv run python -m capture.outline_group write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.outline_group read JOB_DIR RESULT_DIR  # windows/outline_group.tsv
    uv run python -m capture.outline_group mac                      # outline_group.tsv

Each case's base (XlsxWriter's, sheet ``Data``, texts in A1:A10 and B1:F1; for ``above``, summary
rows above their detail) takes a person's keys on whole rows or columns selected from their
cells: on Windows by ``press_keys`` (Shift+Space or Ctrl+Space, then Data > Group as
Shift+Alt+Right, and Hide Detail as Alt A H), the operation listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md;
on the Mac the lines selected through AppleScript, grouped by Command+Shift+K and collapsed by
the Data menu's Group and Outline > Hide Detail, Excel frontmost and the screen unlocked before
each key. Recorded per case: the sheet's ``sheetPr`` and ``sheetFormatPr``, its ``col`` elements
and the elements of rows 1 to 8, as saved.
"""

from __future__ import annotations

import datetime
import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _osascript, _quoted, _stopped

SUITE = "outline_group"
GROUP = "group"
HIDE = "hide"
# case -> (base, commands: each (cells selected, command))
CASES: dict[str, tuple[str, list[tuple[str, str]]]] = {
    "rows": ("plain", [("A2:A4", GROUP)]),
    "nested": ("plain", [("A2:A6", GROUP), ("A3:A4", GROUP)]),
    "columns": ("plain", [("B1:D1", GROUP)]),
    "collapsed rows": ("plain", [("A2:A4", GROUP), ("A2", HIDE)]),
    "collapsed columns": ("plain", [("B1:D1", GROUP), ("B1", HIDE)]),
    "above": ("above", [("A3:A5", GROUP), ("A3", HIDE)]),
}


def _book(path: Path, base: str) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    for r in range(10):
        ws.write(r, 0, f"row {r + 1}")
    for c, letter in enumerate("BCDEF", 1):
        ws.write(0, c, f"col {letter}")
    if base == "above":
        ws.outline_settings(True, False, True, False)
    wb.close()


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    built = {}
    for base in ("plain", "above"):
        built[base] = folder / f"outline_{base}.xlsx"
        _book(built[base], base)
    return {case: built[base] for case, (base, _) in CASES.items()}


def records(data: bytes) -> list[list[str]]:
    """The sheet's ``sheetPr``, ``sheetFormatPr``, ``col`` elements and rows 1 to 8."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    out = []
    for name in ("sheetPr", "sheetFormatPr"):
        m = re.search(rf"<{name}\b[^>]*/>|<{name}\b.*?</{name}>", sheet, re.S)
        out.append(["sheet", name, _one_line(m[0]) if m else "absent"])
    for k, col in enumerate(re.findall(r"<col\b[^>]*/>", sheet)):
        out.append(["col", str(k), col])
    for r in range(1, 9):
        m = re.search(rf'<row r="{r}"[^>]*?(?:/>|>)', sheet)
        out.append(["row", str(r), m[0] if m else "absent"])
    return out


def _is_rows(cells: str) -> bool:
    return cells.startswith("A") and cells != "A1"


def _steps() -> dict[str, list[dict[str, object]]]:
    group = [{"chord": ["shift", "alt", "right"]}, {"wait": 1}]
    hide = [{"key": "alt"}, {"wait": 1}, "a", {"wait": 1}, "h", {"wait": 2}]
    out: dict[str, list[dict[str, object]]] = {}
    for case, (_, commands) in CASES.items():
        steps: list[dict[str, object]] = []
        for cells, command in commands:
            lines = [{"chord": ["shift" if _is_rows(cells) else "ctrl", "space"]}, {"wait": 1}]
            keys = lines + group if command == GROUP else hide
            steps.append({"op": "press_keys", "sheet": "Data", "select": f"Data!{cells}",
                          "keys": keys})  # fmt: skip
        out[case] = steps
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (f"{SUITE}: open a workbook, group rows or columns (Data > Group by keys) and "
               "hide their detail, and save an .xlsx copy")  # fmt: skip
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/outline_group.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of each case's base (built by",
              "  capture/outline_group.py), groups rows or columns and hides their detail by",
              "  keys, and saves an .xlsx copy"]  # fmt: skip
    return apply_job.read(SUITE, "capture/outline_group.py", method, job, result, _steps(), records)


def _lines(cells: str) -> str:
    """The whole rows or columns of ``cells`` (``A2:A4`` gives ``2:4``, ``B1:D1`` ``B:D``)."""
    first, _, last = cells.partition(":")
    last = last or first
    if _is_rows(cells):
        return f"{first[1:]}:{last[1:]}"
    return f"{first[0]}:{last[0]}"


def _command(cells: str, command: str) -> str:
    """Do ``command`` on ``cells`` in the active sheet; why the run must stop, or ``""``."""
    target = cells if command == HIDE else _lines(cells)
    _osascript('tell application "Microsoft Excel"\nactivate\n'
               f"select range {_quoted(target)} of active sheet\nend tell\ndelay 0.5")  # fmt: skip
    if why := _stopped():
        return why
    if command == GROUP:
        done = _osascript('tell application "System Events" to keystroke "k" using '
                          "{command down, shift down}\ndelay 1")  # fmt: skip
    else:
        done = _osascript('tell application "System Events" to tell process "Microsoft Excel" to '
                          'click menu item "Hide Detail" of menu 1 of menu item "Group and '
                          'Outline" of menu "Data" of menu bar 1\ndelay 1')  # fmt: skip
    return _one_line(done.stderr) if done.returncode else ""


def mac() -> Path:
    """The Mac capture: ``tests/captures/outline_group.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built = bases(CONTAINER / "outline_bases")
    lines = []
    for k, (case, (_, commands)) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_group_in{k}.xlsx", CONTAINER / f"xlio_group_out{k}.xlsx"
        src.write_bytes(built[case].read_bytes())
        out.unlink(missing_ok=True)
        a, b = _quoted(src.name), _quoted(out.name)
        why = ""
        try:
            opened = _osascript('tell application "Microsoft Excel"\nset display alerts to false\n'
                                f"open workbook workbook file name {_quoted(str(src))}\n"
                                'activate object worksheet "Data" of active workbook\nactivate\n'
                                "end tell\ndelay 1")  # fmt: skip
            why = _one_line(opened.stderr) if opened.returncode else ""
            for cells, command in commands:
                why = why or _command(cells, command)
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
        f"# suite: {SUITE} (capture/outline_group.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's base built by "
        "capture/outline_group.py, lines selected through AppleScript, grouped by "
        "Command+Shift+K and collapsed by Data > Group and Outline > Hide Detail (System "
        "Events), and an .xlsx copy "
        "saved",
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
