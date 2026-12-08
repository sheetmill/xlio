"""What Excel writes giving whole rows and columns a style with thick borders (Heading 1).

    uv run python -m capture.line_thick write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.line_thick read JOB_DIR RESULT_DIR  # windows/line_thick.tsv
    uv run python -m capture.line_thick mac                      # line_thick.tsv

The base (XlsxWriter's, sheet ``Data``, texts in A1:F10) gives row 4 a height of 30. Each case
gives whole lines the built-in cell style Heading 1 (a thick bottom border): on Windows by the
job format's ``style`` (``Range.Style``), an operation of the format's version after the one
``capture/apply_job.py`` cites; on the Mac by AppleScript's ``style object`` of the range. Cases:
row 3; column B; row 3 then Normal on row 3. Recorded per case: the sheet's ``col`` elements,
rows 1 to 10 (their elements without cells) and ``sheetFormatPr``, where Excel marks rows and the
sheet ``thickTop`` and ``thickBot`` (``thickBottom``).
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

SUITE = "line_thick"
# case -> the styles given to whole lines, in turn
CASES: dict[str, list[tuple[str, str]]] = {
    "row": [("3:3", "Heading 1")],
    "column": [("B:B", "Heading 1")],
    "row_undone": [("3:3", "Heading 1"), ("3:3", "Normal")],
}


def _book(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    for r in range(10):
        ws.write_row(r, 0, [f"{c}{r + 1}" for c in "ABCDEF"])
    ws.set_row(3, 30)
    wb.close()


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / "line_thick_base.xlsx"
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
    return {case: [{"op": "style", "range": f"Data!{lines}", "name": name}
                   for lines, name in styles] for case, styles in CASES.items()}  # fmt: skip


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (f"{SUITE}: open a workbook, give whole rows or columns a built-in cell style "
               "with thick borders, and save an .xlsx copy")  # fmt: skip
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/line_thick.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of the base (built by",
              "  capture/line_thick.py), gives whole lines a built-in cell style (style) and",
              "  saves an .xlsx copy"]  # fmt: skip
    return apply_job.read(SUITE, "capture/line_thick.py", method, job, result, _steps(), records)


def mac() -> Path:
    """The Mac capture: ``tests/captures/line_thick.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built = bases(CONTAINER / "line_thick_bases")
    lines = []
    for k, (case, styles) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_thick_in{k}.xlsx", CONTAINER / f"xlio_thick_out{k}.xlsx"
        src.write_bytes(built[case].read_bytes())
        out.unlink(missing_ok=True)
        a, b = _quoted(src.name), _quoted(out.name)
        try:
            scripts = [
                'tell application "Microsoft Excel"\nset display alerts to false\n'
                f"open workbook workbook file name {_quoted(str(src))}\nend tell\ndelay 1",
                'tell application "Microsoft Excel"\nset s to worksheet "Data" of active workbook\n'
                + "".join(
                    f'set style object of range "{span}" of s to style "{name}" of '
                    "active workbook\n"
                    for span, name in styles
                )
                + "end tell",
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
        f"# suite: {SUITE} (capture/line_thick.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: the base built by capture/line_thick.py, "
        "whole lines given a built-in cell style through AppleScript (style object), "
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
