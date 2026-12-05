"""How Excel names a sheet-level name's sheet in ``docProps/app.xml``'s titles.

    uv run python -m capture.name_titles write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.name_titles read JOB_DIR RESULT_DIR  # .../windows/name_titles.tsv
    uv run python -m capture.name_titles mac                      # tests/captures/name_titles.tsv

One base XlsxWriter builds: sheets whose names a formula would quote or leave plain (a space, a
quote, a leading digit, a cell reference in A1 and R1C1 form, a hyphen, a letter beyond ASCII, a
leading underscore, a period), each with a name ``Local`` scoped to it. Excel opens it and saves
it (on Windows a job with no steps between ``open`` and ``save_as``, version 1 of the format at
https://github.com/sheetmill/sheetmill/blob/d8d04c88aac2674f356600fa5f0adfe60321f925/docs/capture-jobs.md;
on the Mac through AppleScript), and writes ``app.xml`` again. Recorded: each title in
``TitlesOfParts``, in order.
"""

from __future__ import annotations

import datetime
import io
import re
import subprocess
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "name_titles"
SHEETS = ["Data", "Other sheet", "O'Neil", "1st", "A1", "R2C3", "Tab-x", "Ünïcode", "_under",
          "a.b"]  # fmt: skip
CASES: dict[str, list[dict[str, object]]] = {"saved": []}


def _quoted(name: str) -> str:
    return "'" + name.replace("'", "''") + "'"


def base(path: Path) -> None:
    """The workbook: every sheet with a value in A1 and a name ``Local`` scoped to it."""
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    for name in SHEETS:
        wb.add_worksheet(name).write_number(0, 0, 1)
    wb.close()
    # XlsxWriter's define_name does not take every name above: the names go in by hand.
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    names = "".join(
        f'<definedName name="Local" localSheetId="{k}">{_quoted(n).replace("&", "&amp;")}!$A$1'
        "</definedName>"
        for k, n in enumerate(SHEETS)
    )
    book = parts["xl/workbook.xml"].decode()
    book = book.replace("</sheets>", f"</sheets><definedNames>{names}</definedNames>", 1)
    parts["xl/workbook.xml"] = book.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for n, data in parts.items():
            z.writestr(n, data)


def records(data: bytes) -> list[list[str]]:
    """Each title of ``TitlesOfParts``, in order."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        app = z.read("docProps/app.xml").decode()
    titles = re.search(r"<TitlesOfParts>.*?</TitlesOfParts>", app, re.S)
    found = re.findall(r"<vt:lpstr>(.*?)</vt:lpstr>", titles[0] if titles else "", re.S)
    return [["title", str(k), t] for k, t in enumerate(found)]


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = "name_titles: open a workbook of sheet-level names and save an .xlsx copy"
    out.mkdir(parents=True, exist_ok=True)
    path = out / "name_titles_base.xlsx"
    base(path)
    return apply_job.write(job_id, out, purpose, CASES, path)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/name_titles.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of the base (built by",
              "  capture/name_titles.py) and saves an .xlsx copy"]  # fmt: skip
    return apply_job.read(SUITE, "capture/name_titles.py", method, job, result, CASES, records)


def mac() -> Path:
    """The Mac capture: ``tests/captures/name_titles.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    src, out = CONTAINER / "xlio_titles_in.xlsx", CONTAINER / "xlio_titles_out.xlsx"
    base(src)
    out.unlink(missing_ok=True)
    try:
        subprocess.run(["osascript", str(HERE / "style_apply.applescript"), str(src), str(out)],
                       capture_output=True, text=True, check=True,
                       timeout=int(TIME_LIMIT))  # fmt: skip
        lines = ["\t".join(["saved", *r]) for r in records(out.read_bytes())]
    finally:
        src.unlink(missing_ok=True)
        out.unlink(missing_ok=True)
    head = [
        f"# suite: {SUITE} (capture/name_titles.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: the base built by capture/name_titles.py, "
        "opened and saved through AppleScript (style_apply.applescript)",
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
