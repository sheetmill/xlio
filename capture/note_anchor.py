"""Where Excel puts a scripted note's box, and what a scripted hyperlink does to its cell's style.

    uv run python -m capture.note_anchor write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.note_anchor read JOB_DIR RESULT_DIR  # .../windows/note_anchor.tsv
    uv run python -m capture.note_anchor mac                      # tests/captures/note_anchor.tsv

Notes are added (Windows: the job format's ``add_note``, version 1, as listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md;
Mac: AppleScript's ``add comment``) at cells across the sheet (:data:`CELLS`), on a plain base
and on one with column B 30 characters wide and row 3 40 points high, all in one workbook per
base, in the order listed. On the Mac, hyperlinks are also added through AppleScript to a cell
with a value, in two forms Excel's dictionary offers (:data:`LINKS`), to see whether the cell
takes the Hyperlink style. Recorded per case: each note's cell, its box (``x:Anchor``) and
``z-index``, the cells' ``s`` and the style records' cell formats and cell styles, and the
sheet's ``hyperlinks``. Accounts are recorded as anonymous (``capture/identity.py``).
"""

from __future__ import annotations

import datetime
import io
import re
import subprocess
import zipfile
from pathlib import Path

from capture import apply_job, clear_ops, cli
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "note_anchor"
COLUMNS = clear_ops.COLUMNS
CELLS = ("A1", "B2", "C3", "D5", "H10", "Z40", "B1", "A3", "XFD1", "A1048576", "XFD1048576")


def _plain(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    wb.add_worksheet("Data").write_string(0, 0, "link")
    wb.close()


def _sized(path: Path) -> None:
    import xlsxwriter

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    ws.set_column(1, 1, 30)
    ws.set_row(2, 40)
    ws.write_string(0, 0, "link")
    wb.close()


BUILT = {"plain": _plain, "sized": _sized}
LINKS = {
    "link of range": [
        'make new hyperlink at range "A1" of active sheet with properties '
        '{address:"https://example.com/a"}'
    ],
    "link add": [
        'make new hyperlink at active sheet with properties {address:"https://example.com/a", '
        'range object:range "A1" of active sheet}'
    ],
}


def _w(cell: str) -> dict[str, object]:
    return {"op": "add_note", "range": f"Data!{cell}", "text": "note"}


def _m(cell: str) -> str:
    return f'add comment range "{cell}" of active sheet comment text "note"'


WINDOWS_CASES = {f"notes {b}": [_w(c) for c in CELLS] for b in BUILT}
CASES = {**{f"notes {b}": [_m(c) for c in CELLS] for b in BUILT}, **LINKS}


def _base_of(case: str) -> str:
    return case.split()[-1] if case.startswith("notes") else "plain"


def bases(folder: Path) -> dict[str, Path]:
    built = {}
    for kind, make in BUILT.items():
        built[kind] = folder / f"note_anchor_{kind}.xlsx"
        make(built[kind])
    return {case: built[_base_of(case)] for case in CASES}


def records(data: bytes) -> list[list[str]]:
    """Each note's box and ``z-index``, the cells' formats and styles, the hyperlinks."""
    out = []
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = z.namelist()
        vml = next((n for n in names if n.endswith(".vml")), None)
        text = z.read(vml).decode("utf-8", "replace") if vml else ""
        for shape in re.findall(r"<v:shape\b(?!type).*?</v:shape>", text, re.S):
            row = re.search(r"<x:Row>(\d+)</x:Row>", shape)
            col = re.search(r"<x:Column>(\d+)</x:Column>", shape)
            anchor = re.search(r"<x:Anchor>\s*([^<]*?)\s*</x:Anchor>", shape)
            z_index = re.search(r"z-index:(\d+)", shape)
            where = f"{row[1] if row else '?'},{col[1] if col else '?'}"
            box = f"{anchor[1] if anchor else ''} | z {z_index[1] if z_index else ''}"
            out.append(["note", where, box])
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        for m in re.finditer(r'<c r="([A-Z]+\d+)"[^>]*?(?:/>|>.*?</c>)', sheet, re.S):
            out.append(["cell", m[1], m[0]])
        links = re.search(r"<hyperlinks>.*?</hyperlinks>", sheet, re.S)
        out.append(["sheet", "hyperlinks", links[0] if links else "absent"])
        styles = z.read("xl/styles.xml").decode()
        for name in ("cellXfs", "cellStyleXfs", "cellStyles"):
            m = re.search(rf"<{name}\b.*?</{name}>", styles, re.S)
            out.append(["styles", name, clear_ops._one_line(m[0]) if m else "absent"])
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = "note_anchor: open a workbook, add notes across the sheet and save an .xlsx copy"
    out.mkdir(parents=True, exist_ok=True)
    built = bases(out)
    return apply_job.write(job_id, out, purpose, WINDOWS_CASES,
                           {c: built[c] for c in WINDOWS_CASES})  # fmt: skip


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/note_anchor.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of each case's base (built by",
              "  capture/note_anchor.py), adds the notes and saves an .xlsx copy"]  # fmt: skip
    return apply_job.read(SUITE, "capture/note_anchor.py", method, job, result, WINDOWS_CASES,
                          records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/note_anchor.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built = bases(CONTAINER)
    lines = []
    try:
        for k, (case, statements) in enumerate(CASES.items()):
            src, out = CONTAINER / f"xlio_anchor_in{k}.xlsx", CONTAINER / f"xlio_anchor_out{k}.xlsx"
            src.write_bytes(built[case].read_bytes())
            out.unlink(missing_ok=True)
            try:
                run = subprocess.run(
                    ["osascript", str(HERE / "style_apply.applescript"), str(src), str(out),
                     *statements],
                    capture_output=True, text=True, check=False, timeout=int(TIME_LIMIT),
                )  # fmt: skip
                if run.returncode != 0 or not out.exists():
                    said = re.search(r"error: (.*)", run.stderr)
                    error = clear_ops._one_line(said[1] if said else run.stderr)[:200]
                    lines.append("\t".join([case, "refused", "", error]))
                else:
                    lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
            finally:
                src.unlink(missing_ok=True)
                out.unlink(missing_ok=True)
            print(case, flush=True)
    finally:
        for path in set(built.values()):
            path.unlink(missing_ok=True)
    head = [
        f"# suite: {SUITE} (capture/note_anchor.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's base built by "
        "capture/note_anchor.py, notes or hyperlinks added through AppleScript "
        "(style_apply.applescript) and the workbook saved",
        "\t".join(COLUMNS),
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
