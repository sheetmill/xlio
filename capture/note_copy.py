"""Where Excel puts the box of a note it copies, for boxes at several offsets and sizes.

    uv run python -m capture.note_copy write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.note_copy read JOB_DIR RESULT_DIR  # windows/note_copy.tsv
    uv run python -m capture.note_copy mac                      # note_copy.tsv

The base (XlsxWriter's, then ``xlio.edit``'s notes): sheet ``Data`` holds notes on B2, B6, B10,
B14 and B18 (author ``Ann``), their boxes at the anchors of :data:`NOTES` (offsets from 0 to 63
pixels, boxes two to three columns wide and four rows high); sheet ``Other`` is empty. Each case
copies B1:B20 by the object model (Windows: the job format's ``copy_range``, as listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md;
the Mac: AppleScript's ``copy range`` with a destination): to E3 on the same sheet, or to C5 on
``Other``. Recorded per case: what ``capture/copies.py`` records (every sheet's VML part whole).
"""

from __future__ import annotations

import datetime
from pathlib import Path

from capture import apply_job, cli, copies
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _osascript, _quoted

SUITE = "note_copy"
# cell (row, column) -> the box's x:Anchor (left column and offset, top row and offset, right
# column and offset, bottom row and offset; 0-based, offsets in pixels)
NOTES: dict[tuple[int, int], tuple[int, int, int, int, int, int, int, int]] = {
    (2, 2): (2, 15, 0, 10, 4, 31, 4, 9),
    (6, 2): (2, 0, 4, 0, 4, 0, 8, 0),
    (10, 2): (2, 7, 8, 3, 4, 20, 12, 19),
    (14, 2): (2, 40, 12, 17, 5, 5, 16, 1),
    (18, 2): (3, 63, 16, 19, 6, 10, 20, 15),
}
CASES = {"same": "Data!E3", "other": "Other!C5"}
AREA = "B1:B20"


def _book(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    import xlio.edit
    from xlio.edit import NoteBox

    plain = path.with_name(path.stem + "_plain.xlsx")
    wb = xlsxwriter.Workbook(str(plain))
    ws = wb.add_worksheet("Data")
    wb.add_worksheet("Other")
    for row, column in NOTES:
        ws.write_string(row - 1, column - 1, f"r{row}")
    wb.close()
    with xlio.edit.open(plain) as package:
        sheet = package.sheet("Data")
        for (row, column), a in NOTES.items():
            left = a[0] * 48 + a[1] * 0.75
            top = a[2] * 15 + a[3] * 0.75
            width = (a[4] - a[0]) * 48 + (a[5] - a[1]) * 0.75
            height = (a[6] - a[2]) * 15 + (a[7] - a[3]) * 0.75
            sheet.set_note(row, column, f"note {row}", author="Ann",
                           box=NoteBox(a, left, top, width, height))  # fmt: skip
        package.save(path)
    plain.unlink()


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / "note_copy_base.xlsx"
    _book(path)
    return dict.fromkeys(CASES, path)


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [{"op": "copy_range", "range": f"Data!{AREA}", "destination": dest}]
            for case, dest in CASES.items()}  # fmt: skip


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, copy a range holding notes by the object model, and save "
        "an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/note_copy.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of the base (built by",
        "  capture/note_copy.py), copies a range holding notes (copy_range) and saves an",
        "  .xlsx copy; accounts recorded as anonymous (capture/identity.py)",
    ]
    return apply_job.read(SUITE, "capture/note_copy.py", method, job, result, _steps(),
                          copies.records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/note_copy.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built = bases(CONTAINER / "note_copy_bases")
    lines = []
    for k, (case, dest) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_ncopy_in{k}.xlsx", CONTAINER / f"xlio_ncopy_out{k}.xlsx"
        src.write_bytes(built[case].read_bytes())
        out.unlink(missing_ok=True)
        a, b = _quoted(src.name), _quoted(out.name)
        sheet, _, cell = dest.partition("!")
        try:
            scripts = [
                'tell application "Microsoft Excel"\nset display alerts to false\n'
                f"open workbook workbook file name {_quoted(str(src))}\nend tell\ndelay 1",
                'tell application "Microsoft Excel"\n'
                f'copy range (range {_quoted(AREA)} of worksheet "Data" of active workbook) '
                f"destination (range {_quoted(cell)} of worksheet {_quoted(sheet)} of active "
                "workbook)\nend tell",
                'tell application "Microsoft Excel" to save workbook as active workbook '
                f"filename {_quoted(str(out))} file format workbook normal file format",
            ]
            why = ""
            for script in scripts:
                done = _osascript(script)
                if done.returncode:
                    why = copies._one_line(done.stderr)
                    break
            if why or not out.exists():
                lines.append("\t".join([case, "refused", "", (why or "no copy")[:300]]))
            else:
                lines += ["\t".join([case, *r]) for r in copies.records(out.read_bytes())]
        finally:
            _osascript('tell application "Microsoft Excel"\n'
                       f"if exists workbook {a} then close workbook {a} saving no\n"
                       f"if exists workbook {b} then close workbook {b} saving no\n"
                       "set display alerts to true\nend tell")  # fmt: skip
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    head = [
        f"# suite: {SUITE} (capture/note_copy.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: the base built by capture/note_copy.py, "
        "B1:B20 copied through AppleScript (copy range with a destination), and an .xlsx copy "
        "saved; accounts recorded as anonymous (capture/identity.py)",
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
