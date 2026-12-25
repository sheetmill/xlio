"""What Excel does with a form control's place that has lost its rows.

    uv run python -m capture.control_rows write JOB_ID OUT_DIR    # the Windows job
    uv run python -m capture.control_rows read JOB_DIR RESULT_DIR
    uv run python -m capture.control_rows mac
    uv run python -m capture.control_rows mac_repair  # Excel's question answered
    uv run python -m capture.control_rows write_repair CASE JOB_ID OUT_DIR  # by a person, Windows
    uv run python -m capture.control_rows read_repair JOB_DIR RESULT_DIR NOTE...

A sheet says where a form control stands in ``<controls>``, by ``<xdr:col>`` and ``<xdr:row>``; its
drawing part and its VML say it too. xlio 0.9.0 to 0.12.0, unhiding or resetting rows below the
cells, took the ``<xdr:row>`` tags away and left their numbers as loose text. The files
(:data:`CASES`) are ``tests/files/excel/controls.xlsx`` as it is, and as 0.12.0 saved it with rows 6
to 25 shown (:func:`damaged`, every tag gone) and with row 6 alone (the first tag gone). Each is
opened with alerts off, so that one Excel would repair is refused, and saved as a copy: rows give
each control's place in the copy, in the sheet, the drawing part and the VML, and on the Mac what
Excel says of the shape while the file is open.

``mac_repair`` opens the damaged files as by a double click, alerts on, and answers Yes to Excel's
question whether to recover the content: rows give what each box says and its buttons, and where
each control stands in the repaired workbook, saved. In Windows a person answers it: the job
(``write_repair``) opens one file, waits, then reads the cells, saves a copy and pictures the sheet;
``read_repair`` takes the words the person reports of Excel's dialogs.
"""

from __future__ import annotations

import datetime
import hashlib
import io
import json
import re
import subprocess
import sys
import time
import zipfile
from pathlib import Path

from capture import cli
from capture.csv_job import REQUIRES
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _osascript, _quoted

SUITE = "control_rows"
SOURCE = CAPTURES.parent / "files" / "excel" / "controls.xlsx"
SHEET = "xl/worksheets/sheet1.xml"
CASES = {"whole": 0, "one": 1, "all": 20}
"""Case -> how many ``<xdr:row>`` are gone from the sheet, the first ones."""
COLUMNS = ["case", "what", "name", "value"]
PICTURES = Path(__file__).resolve().parent / "build" / SUITE


def damaged(data: bytes, tags: int) -> bytes:
    """``data`` as xlio 0.12.0 saves it with ``tags`` rows from row 6 shown: its sheet's first
    ``tags`` ``<xdr:row>`` tags gone, their numbers kept, and those rows written, empty."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename == SHEET and tags:
                body = re.sub(rb"<xdr:row>(\d+)</xdr:row>", rb"\1", body, count=tags)
                shown = "".join(f'<row r="{r}" x14ac:dyDescent="0.2"/>' for r in range(6, 6 + tags))
                body = body.replace(b"</sheetData>", shown.encode() + b"</sheetData>")
            dst.writestr(info.filename, body, zipfile.ZIP_DEFLATED)
    return out.getvalue()


def _anchor(text: str) -> str:
    """The rows and columns of an anchor, tags of no name but ``row`` and ``col`` told."""
    marks = re.findall(r"<(?:\w+:)?(from|to|col|row)>(-?\d*)", text)
    return " ".join(f"{name}{value}" for name, value in marks)


def places(copy: bytes) -> list[list[str]]:
    """Each control's place in a workbook: in the sheet, the drawing part and the VML."""
    out: list[list[str]] = []
    with zipfile.ZipFile(io.BytesIO(copy)) as z:
        names = z.namelist()
        sheet = z.read(SHEET).decode("utf-8")
        for name, body in re.findall(r'<control [^>]*?name="([^"]*)"[^>]*>(.*?)</control>', sheet,
                                     re.S):  # fmt: skip
            found = re.search(r"<anchor\b.*?</anchor>", body, re.S)
            out.append(["sheet", name, _anchor(found[0]) if found else "none"])
        for part in sorted(n for n in names if re.fullmatch(r"xl/drawings/drawing\d+\.xml", n)):
            text = z.read(part).decode("utf-8")
            for body in re.findall(r"<xdr:twoCellAnchor\b.*?</xdr:twoCellAnchor>", text, re.S):
                name = re.search(r'<xdr:cNvPr [^>]*?name="([^"]*)"', body)
                out.append(["drawing", name[1] if name else "", _anchor(body)])
        for part in sorted(n for n in names if n.endswith(".vml")):
            text = z.read(part).decode("utf-8")
            for shape, anchor in re.findall(r'<v:shape id="([^"]*)".*?<x:Anchor>(.*?)</x:Anchor>',
                                            text, re.S):  # fmt: skip
                out.append(["vml", shape, "".join(anchor.split())])
        cells = re.search(r"<sheetData>.*?</sheetData>", sheet, re.S)
        out.append(["cells", "", str(len(re.findall(r"<c ", cells[0]))) if cells else "none"])
        controls = [n for n in names if re.fullmatch(r"xl/ctrlProps/ctrlProp\d+\.xml", n)]
        out.append(["parts", "controls", str(len(controls))])
    return out


def write(job_id: str, out: Path) -> Path:
    """The Windows job."""
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    books = []
    for case, tags in CASES.items():
        (folder / "files" / f"{case}.xlsx").write_bytes(damaged(SOURCE.read_bytes(), tags))
        books.append({"file": f"{case}.xlsx", "steps": [
            {"op": "open"},
            {"op": "press_keys", "id": "look", "select": "A1", "keys": [{"picture": case}]},
            {"op": "save_as", "name": f"{case}.saved.xlsx", "format": "xlsx"},
        ]})  # fmt: skip
    (folder / "files" / "control.xlsx").write_bytes(SOURCE.read_bytes())
    job = {
        "schema": 1, "job_id": job_id, "package": "xlio",
        "purpose": "form controls whose place in the sheet has lost its rows, opened and saved",
        "requires": REQUIRES, "limits": {"job_seconds": 600, "step_seconds": 120}, "audit": False,
        "on_refused_open": "record", "control": "control.xlsx", "workbooks": books,
    }  # fmt: skip
    (folder / "job.json").write_text(json.dumps(job, indent=1) + "\n", encoding="utf-8")
    return folder


def _rows(case: str, copy: Path | None, error: str) -> list[str]:
    if copy is None:
        return ["\t".join([case, "opened", "", f"refused {' '.join(error.split())}"])]
    held = [["opened", "", "yes"], *places(copy.read_bytes())]
    return ["\t".join([case, *row]) for row in held]


def _said(error: object) -> str:
    """Excel's own words of a refused open, and its error number."""
    if isinstance(error, dict):
        return f"{error.get('description')} ({error.get('scode')})"
    return str(error)[:200]


def read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/control_rows.tsv`` and its job."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    header = outcome["header"]
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    if header["manifest_sha256"] != hashlib.sha256((job / "job.json").read_bytes()).hexdigest():
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    lines: list[str] = []
    for case, book in zip(CASES, outcome["workbooks"], strict=True):
        first = book["steps"][0]
        copy = result / "artifacts" / f"{case}.saved.xlsx"
        opened = first["status"] == "ok"
        lines += _rows(case, copy if opened else None,
                       _said(first.get("result") or first.get("error")))  # fmt: skip
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    out = CAPTURES / "windows" / f"{SUITE}.tsv"
    write_capture(out, [
        f"# suite: {SUITE}",
        "# generator: capture/control_rows.py",
        "# method: the job beside this file opens each workbook with alerts off and saves a copy,",
        "#   read for where each control stands",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        "\t".join(COLUMNS), *lines,
    ])  # fmt: skip
    out.with_suffix(".job.json").write_bytes((job / "job.json").read_bytes())
    return out


REPAIR = f"{SUITE}_repair"


_BOXES = """on run argv
set answers to argv
set out to ""
tell application "System Events" to tell process "Microsoft Excel"
repeat with w in windows
if subrole of w is not "AXStandardWindow" then
set es to {}
repeat with e in UI elements of w
set end of es to contents of e
try
repeat with f in UI elements of e
set end of es to contents of f
end repeat
end try
end repeat
set out to out & "BOX" & linefeed
repeat with e in es
try
if role of e is "AXButton" then
if answers contains (name of e as text) then
set out to out & "PRESSED " & (name of e) & linefeed
click e
return out
end if
set out to out & "BUTTON " & (name of e) & linefeed
else if role of e is "AXStaticText" then
set out to out & "TEXT " & (name of e) & linefeed
else if role of e is "AXTextArea" then
set out to out & "TEXT " & (value of e) & linefeed
end if
end try
end repeat
end if
end repeat
end tell
return out
end run"""
_ANSWERS = ("Yes", "Delete", "Close", "OK")
"""The buttons pressed, the first of them a box has: Delete drops the log of the repair."""


def _boxes(*answers: str) -> list[str]:
    """What Excel's boxes say, up to a button among ``answers``, which is pressed."""
    run = subprocess.run(["osascript", "-e", _BOXES, *answers], capture_output=True, text=True,
                         timeout=60, check=False)  # fmt: skip
    return [line for line in run.stdout.splitlines() if line.strip()]


def _answered(case: str) -> list[str]:
    """Read and answer each box Excel shows: its rows, until none is left."""
    lines: list[str] = []
    quiet = 0
    for _ in range(60):
        time.sleep(1)
        shown = _boxes()
        buttons = [x.removeprefix("BUTTON ") for x in shown if x.startswith("BUTTON ")]
        answer = next((a for a in _ANSWERS if a in buttons), None)
        if answer is None:  # none, or one not drawn whole yet
            quiet += 1
            if quiet < 6:
                continue
            if shown:
                sys.exit(f"a box this script does not answer: {shown}")
            return lines
        quiet = 0
        told = [x for x in shown if x.startswith("TEXT ") and x != "TEXT missing value"]
        said = [x.removeprefix("TEXT ") for x in told]
        lines.append("\t".join([case, "box", "|".join(buttons), " ".join(" ".join(said).split())]))
        _boxes(answer)
    sys.exit(f"boxes without end: {lines[-1]}")


def mac_repair() -> Path:
    """The Mac capture of the repair, ``tests/captures/control_rows_repair.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    PICTURES.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    for case, tags in CASES.items():
        if not tags:
            continue
        src, copy = CONTAINER / f"xlio_{case}.xlsx", CONTAINER / f"xlio_{case}_saved.xlsx"
        copy.unlink(missing_ok=True)
        src.write_bytes(damaged(SOURCE.read_bytes(), tags))
        try:
            _osascript('tell application "Microsoft Excel" to set display alerts to true')
            subprocess.run(["open", "-a", "Microsoft Excel", str(src)], check=True)
            lines += _answered(case)
            count = _osascript('tell application "Microsoft Excel" to count of workbooks')
            lines.append("\t".join([case, "workbooks", "", count.stdout.strip()]))
            if count.stdout.strip() != "1":
                continue
            shapes = _shapes()
            subprocess.run(["screencapture", "-x", str(PICTURES / f"{case}-repaired.png")],
                           check=False)  # fmt: skip
            saved = _osascript(
                'tell application "Microsoft Excel"\nset display alerts to false\n'
                f"save workbook as active workbook filename {_quoted(str(copy))} "
                "file format workbook normal file format\nend tell"
            )
            if saved.returncode:
                sys.exit(saved.stderr.strip())
            lines += _rows(case, copy, "") + ["\t".join([case, *s]) for s in shapes]
        finally:
            _osascript(
                'tell application "Microsoft Excel"\nset display alerts to false\n'
                "if (count of workbooks) > 0 then close active workbook saving no\n"
                "set display alerts to true\nend tell"
            )
            src.unlink(missing_ok=True)
            copy.unlink(missing_ok=True)
    out = CAPTURES / f"{REPAIR}.tsv"
    write_capture(out, [
        f"# suite: {REPAIR} (capture/control_rows.py mac_repair); Excel {version} for Mac",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each workbook opened as by a double click, "
        "Excel's boxes read and answered Yes, then Delete (the log), what is then open saved as "
        "a copy, read for where each control stands",
        "\t".join(COLUMNS), *lines,
    ])  # fmt: skip
    return out


def write_repair(case: str, job_id: str, out: Path) -> Path:
    """The Windows job that opens one damaged file and has a person answer Excel."""
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    name = f"{case}.xlsx"
    (folder / "files" / name).write_bytes(damaged(SOURCE.read_bytes(), CASES[case]))
    job = {
        "schema": 1, "job_id": job_id, "package": "xlio",
        "purpose": "form controls that lost their rows: Excel's repair, answered by a person",
        "requires": REQUIRES, "needs_person": True,
        "limits": {"job_seconds": 3600, "step_seconds": 1800}, "audit": False,
        "workbooks": [{"file": name, "steps": [
            {"op": "open", "repair": "person",
             "message": f"Excel will open {name} in the Windows VM.",
             "expect": "Excel asks whether to recover the content: click Yes. A second dialog says "
                       "what was repaired or removed: copy or photograph its words, then click "
                       "Close. If Excel says something else, note its words and click OK"},
            {"op": "read", "id": "cells", "range": "A1:D30", "props": ["formula2", "text"]},
            {"op": "save_as", "name": f"{case}.saved.xlsx", "format": "xlsx"},
            {"op": "press_keys", "id": "look", "select": "A1",
             "keys": [{"picture": f"{case}_repaired"}]},
        ]}],
    }  # fmt: skip
    (folder / "job.json").write_text(json.dumps(job, indent=1) + "\n", encoding="utf-8")
    return folder


def read_repair(job: Path, result: Path, notes: list[str]) -> Path:
    """``tests/captures/windows/control_rows_repair.tsv`` and its job; ``notes``: each dialog's
    words, as the person gives them."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    header = outcome["header"]
    if header["manifest_sha256"] != hashlib.sha256((job / "job.json").read_bytes()).hexdigest():
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    (book,) = outcome["workbooks"]
    case = book["file"].removesuffix(".xlsx")
    lines = ["\t".join([case, "box", "", " ".join(note.split())]) for note in notes]
    copy = result / "artifacts" / f"{case}.saved.xlsx"
    first = book["steps"][0]
    lines += _rows(case, copy if copy.exists() else None,
                   _said(first.get("result") or first.get("error")))  # fmt: skip
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    out = CAPTURES / "windows" / f"{REPAIR}.tsv"
    write_capture(out, [
        f"# suite: {REPAIR}",
        "# generator: capture/control_rows.py",
        "# method: the job beside this file opens the damaged workbook as by a double click; a",
        "#   person answers Excel (Yes, then Close) and gives a dialog's words (box); what is",
        "#   then open is saved as a copy, read for where each control stands",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        "\t".join(COLUMNS), *lines,
    ])  # fmt: skip
    out.with_suffix(".job.json").write_bytes((job / "job.json").read_bytes())
    return out


def _shapes() -> list[list[str]]:
    """What Excel says of each shape of the open workbook: its name and place in points."""
    script = (
        'tell application "Microsoft Excel"\nset out to ""\nset w to active sheet\n'
        "repeat with k from 1 to count of shapes of w\nset s to shape k of w\n"
        'set out to out & (name of s) & "|" & (top of s) & " " & (left position of s) & " " & '
        '(height of s) & " " & (width of s) & linefeed\nend repeat\nreturn out\nend tell'
    )
    run = _osascript(script)
    if run.returncode:
        return [["shape", "", " ".join(run.stderr.split())[:160]]]
    return [["shape", *line.split("|", 1)] for line in run.stdout.splitlines() if "|" in line]


def mac() -> Path:
    """The Mac capture, ``tests/captures/control_rows.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    PICTURES.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    for case, tags in CASES.items():
        src, copy = CONTAINER / f"xlio_{case}.xlsx", CONTAINER / f"xlio_{case}_saved.xlsx"
        copy.unlink(missing_ok=True)
        src.write_bytes(damaged(SOURCE.read_bytes(), tags))
        try:
            opened = _osascript(
                'tell application "Microsoft Excel"\nset display alerts to false\nactivate\n'
                f"open workbook workbook file name {_quoted(str(src))}\ndelay 1\nend tell"
            )
            if opened.returncode:
                lines += _rows(case, None, opened.stderr.strip().rpartition("error: ")[2][:200])
                continue
            shapes = _shapes()
            subprocess.run(["screencapture", "-x", str(PICTURES / f"{case}.png")], check=False)
            saved = _osascript(
                'tell application "Microsoft Excel" to save workbook as active workbook '
                f"filename {_quoted(str(copy))} file format workbook normal file format"
            )
            if saved.returncode:
                sys.exit(saved.stderr.strip())
            lines += _rows(case, copy, "") + ["\t".join([case, *s]) for s in shapes]
        finally:
            _osascript(
                'tell application "Microsoft Excel"\nif (count of workbooks) > 0 then '
                "close active workbook saving no\nset display alerts to true\nend tell"
            )
            src.unlink(missing_ok=True)
            copy.unlink(missing_ok=True)
    out = CAPTURES / f"{SUITE}.tsv"
    write_capture(out, [
        f"# suite: {SUITE} (capture/control_rows.py mac); Excel {version} for Mac",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each workbook opened with alerts off, its "
        "shapes' top, left, height and width read, and saved as a copy, read for where each stands",
        "\t".join(COLUMNS), *lines,
    ])  # fmt: skip
    return out


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (write, ["job_id", "out:path"], "write the Windows job"),
        "read": (read, ["job:path", "result:path"], "read the job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "write_repair": (write_repair, ["case=one|all", "job_id", "out:path"],
                         "write the repair's Windows job, which needs a person"),
        "read_repair": (read_repair, ["job:path", "result:path", "notes..."],
                        "read the repair job's result, with the dialogs' words"),
        "mac_repair": (mac_repair, [], "answer the repair in Excel for Mac"),
    })  # fmt: skip
