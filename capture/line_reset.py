"""What Excel leaves of whole columns and rows cut away, and writes for the lines they go to.

    uv run python -m capture.line_reset write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.line_reset read JOB_DIR RESULT_DIR  # windows/line_reset.tsv
    uv run python -m capture.line_reset mac                      # line_reset.tsv

The base (XlsxWriter's, sheet ``Data``, texts in A1:F10) gives column B a width of 20 and a
bold format, and row 3 a height of 30, a bold format and an outline level of 1. Each case cuts
whole lines and pastes them elsewhere: on Windows by the job format's ``cut_range``
(``Range.Cut`` with a destination, the lines given as the cells they span), an operation of the
format's version after the one ``capture/apply_job.py`` cites; on the Mac by AppleScript's
``cut range`` then ``paste worksheet``. Cases: column B to E; row 3 to row 8. Recorded per case:
the sheet's ``col`` elements, rows 1 to 10, and ``sheetFormatPr``.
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
from capture.text_entry import _osascript, _quoted

SUITE = "line_reset"
# case -> (lines cut, lines pasted to)
CASES = {"column": ("B:B", "E:E"), "row": ("3:3", "8:8")}


def _cells(lines: str) -> str:
    first, last = lines.split(":")
    return f"A{first}:XFD{last}" if first.isdigit() else f"{first}1:{last}1048576"


def _book(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    for r in range(10):
        ws.write_row(r, 0, [f"{c}{r + 1}" for c in "ABCDEF"])
    bold = wb.add_format({"bold": True})
    ws.set_column(1, 1, 20, bold)
    ws.set_row(2, 30, bold, {"level": 1})
    wb.close()


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / "line_reset_base.xlsx"
    _book(path)
    return dict.fromkeys(CASES, path)


def records(data: bytes) -> list[list[str]]:
    """The ``col`` elements, rows 1 to 10 and ``sheetFormatPr``."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    out = [["col", str(k), c] for k, c in enumerate(re.findall(r"<col\b[^>]*/>", sheet))]
    for r in range(1, 11):
        m = re.search(rf'<row r="{r}"[^>]*?(?:/>|>)', sheet)
        out.append(["row", str(r), m[0] if m else "absent"])
    m = re.search(r"<sheetFormatPr\b[^>]*/>", sheet)
    out.append(["sheet", "sheetFormatPr", m[0] if m else "absent"])
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [{"op": "cut_range", "range": f"Data!{_cells(src)}",
                    "destination": f"Data!{_cells(dst)}"}]
            for case, (src, dst) in CASES.items()}  # fmt: skip


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (f"{SUITE}: open a workbook, cut whole columns or rows with sizes and formats of "
               "their own and paste them elsewhere, and save an .xlsx copy")  # fmt: skip
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/line_reset.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of the base (built by",
              "  capture/line_reset.py), cuts whole lines and pastes them elsewhere (cut_range)",
              "  and saves an .xlsx copy"]  # fmt: skip
    return apply_job.read(SUITE, "capture/line_reset.py", method, job, result, _steps(), records)


def mac() -> Path:
    """The Mac capture: ``tests/captures/line_reset.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built = bases(CONTAINER / "line_reset_bases")
    lines = []
    for k, (case, (src_lines, dst_lines)) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_lines_in{k}.xlsx", CONTAINER / f"xlio_lines_out{k}.xlsx"
        src.write_bytes(built[case].read_bytes())
        out.unlink(missing_ok=True)
        a, b = _quoted(src.name), _quoted(out.name)
        try:
            scripts = [
                'tell application "Microsoft Excel"\nset display alerts to false\n'
                f"open workbook workbook file name {_quoted(str(src))}\nend tell\ndelay 1",
                'tell application "Microsoft Excel"\nset s to worksheet "Data" of active workbook\n'
                f'activate object s\ncut range range "{src_lines}" of s\n'
                f'paste worksheet s destination range "{dst_lines}" of s\nend tell',
                'tell application "Microsoft Excel" to save workbook as active workbook '
                f"filename {_quoted(str(out))} file format workbook normal file format",
            ]
            why = ""
            for script in scripts:
                done = _osascript(script)
                if done.returncode:
                    why = _one_line(done.stderr)
                    break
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
        f"# suite: {SUITE} (capture/line_reset.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: the base built by capture/line_reset.py, "
        "whole lines cut and pasted elsewhere through AppleScript (cut range, paste worksheet), "
        "and an .xlsx copy saved",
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
