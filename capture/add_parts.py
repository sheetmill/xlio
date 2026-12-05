"""How Excel writes notes, threaded comments, links, tables, conditional formats and validation.

    uv run python -m capture.add_parts write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.add_parts read JOB_DIR RESULT_DIR  # .../windows/add_parts.tsv
    uv run python -m capture.add_parts mac                      # tests/captures/add_parts.tsv

Notes and threaded comments are added in Excel, on a plain workbook (sheet ``Data``, numbers in
A1:C3) or on ``capture/clear_ops.py``'s base with notes: one note, two in reverse cell order, one
beside the notes a workbook has; one thread, two in reverse order (Windows only: Excel's
AppleScript adds no thread). On Windows through the job format's ``add_note`` and
``add_threaded_comment`` (version 1, as listed at
https://github.com/sheetmill/sheetmill/blob/ec7b5d6c5340e650e10b064d7b3a250b889bc862/docs/capture-jobs.md),
on the Mac through AppleScript's ``add comment``. Hyperlinks, tables, conditional formats and
validation have no operation in the job format: bases XlsxWriter builds with them are opened and
saved, on both platforms, recording the form Excel saves them in. Every account a save names is
recorded as anonymous (``capture/identity.py``). Recorded per case: what ``capture/clear_ops.py``
records, each table part whole, the sheet's ``tableParts`` and ``dataValidations``, and the style
records' ``dxf`` entries.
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

SUITE = "add_parts"
COLUMNS = clear_ops.COLUMNS


def _plain(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    for r in range(3):
        ws.write_row(r, 0, [r * 3 + c for c in range(3)])
    wb.close()


def _table(path: Path) -> None:
    import xlsxwriter

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    columns = [
        {"header": "One", "total_string": "Total"},
        {"header": "Two", "total_function": "sum"},
        {"header": "Three", "total_function": "average"},
    ]
    data = [[1, 2, 3], [4, 5, 6], [7, 8, 9]]
    ws.add_table("A1:C5", {"data": data, "total_row": True, "columns": columns})
    ws.add_table("E1:F3", {"data": [[1, 2], [3, 4]], "style": "Table Style Light 9"})
    wb.close()


def _formats(path: Path) -> None:
    import xlsxwriter

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    red = wb.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006"})
    for r in range(6):
        ws.write_row(r, 0, [r + c for c in range(9)])
    cell = {"type": "cell", "criteria": ">", "value": 5, "format": red}
    ws.conditional_format("A1:A6", cell)
    ws.conditional_format("B1:B6", {"type": "formula", "criteria": "=$B1>3", "format": red})
    ws.conditional_format("C1:C6", {"type": "3_color_scale"})
    ws.conditional_format("D1:D6", {"type": "data_bar", "data_bar_2010": True})
    ws.conditional_format("E1:E6", {"type": "icon_set", "icon_style": "3_traffic_lights"})
    ws.conditional_format("F1:F6", {"type": "top", "value": 2, "format": red})
    ws.conditional_format("G1:G6", {"type": "text", "criteria": "containing", "value": "x",
                                    "format": red})  # fmt: skip
    ws.conditional_format("H1:H6", {"type": "duplicate", "format": red})
    wb.close()


def _validation(path: Path) -> None:
    import xlsxwriter

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    other = wb.add_worksheet("Lists")
    other.write_column(0, 0, ["Open", "Closed"])
    ws.data_validation("A1:A5", {"validate": "list", "source": ["Open", "Closed"]})
    ws.data_validation("B1:B5", {"validate": "integer", "criteria": "between", "minimum": 0,
                                 "maximum": 10, "input_title": "Count",
                                 "input_message": "0 to 10", "error_type": "warning"})  # fmt: skip
    ws.data_validation("C1:C5", {"validate": "custom", "value": "=C1>A1"})
    ws.data_validation("D1:D5", {"validate": "list", "source": "=Lists!$A$1:$A$2"})
    ws.data_validation("E1:E5", {"validate": "length", "criteria": "<=", "value": 5,
                                 "show_error": False})  # fmt: skip
    wb.close()


BUILT = {"plain": _plain, "notes": clear_ops._notes, "links": clear_ops._links,
         "tables": _table, "formats": _formats, "validation": _validation}  # fmt: skip


def _note(cell: str, text: str) -> dict[str, object]:
    return {"op": "add_note", "range": f"Data!{cell}", "text": text}


def _thread(cell: str, text: str) -> dict[str, object]:
    return {"op": "add_threaded_comment", "range": f"Data!{cell}", "text": text}


def _m_note(cell: str, text: str) -> str:
    return f'add comment range "{cell}" of active sheet comment text "{text}"'


# case -> (base, Windows steps or None, Mac statements or None)
PAIRS: dict[str, tuple[str, list[dict[str, object]] | None, list[str] | None]] = {
    "plain": ("plain", [], []),
    "note one": ("plain", [_note("A1", "first")], [_m_note("A1", "first")]),
    "note two": ("plain", [_note("B2", "second"), _note("A1", "first")],
                 [_m_note("B2", "second"), _m_note("A1", "first")]),
    "note beside": ("notes", [_note("D7", "added")], [_m_note("D7", "added")]),
    "thread one": ("plain", [_thread("A1", "first")], None),
    "thread two": ("plain", [_thread("B2", "second"), _thread("A1", "first")], None),
    "links saved": ("links", [], []),
    "tables saved": ("tables", [], []),
    "formats saved": ("formats", [], []),
    "validation saved": ("validation", [], []),
}  # fmt: skip
WINDOWS_CASES = {c: w for c, (_, w, _) in PAIRS.items() if w is not None}
CASES = {c: m for c, (_, _, m) in PAIRS.items() if m is not None}


def bases(folder: Path) -> dict[str, Path]:
    built = {}
    for kind, make in BUILT.items():
        built[kind] = folder / f"add_parts_{kind}.xlsx"
        make(built[kind])
    return {case: built[base] for case, (base, _, _) in PAIRS.items()}


def records(data: bytes) -> list[list[str]]:
    """``clear_ops.records``, the tables, the validations and the ``dxf`` records."""
    out = clear_ops.records(data)
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        for name in ("tableParts", "dataValidations"):
            m = re.search(rf"<{name}\b.*?</{name}>|<{name}\b[^>]*/>", sheet, re.S)
            out.append(["sheet", name, clear_ops._one_line(m[0]) if m else "absent"])
        for name in sorted(n for n in z.namelist() if n.startswith("xl/tables/")):
            out.append(["part", name, clear_ops._one_line(z.read(name).decode())])
        styles = z.read("xl/styles.xml").decode()
        m = re.search(r"<dxfs\b.*?</dxfs>|<dxfs\b[^>]*/>", styles, re.S)
        out.append(["styles", "dxfs", clear_ops._one_line(m[0]) if m else "absent"])
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("add_parts: open a workbook, add notes or threaded comments where a case says "
               "(or none) and save an .xlsx copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    built = bases(out)
    return apply_job.write(
        job_id, out, purpose, WINDOWS_CASES, {c: built[c] for c in WINDOWS_CASES}
    )


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/add_parts.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of each case's base (built by",
              "  capture/add_parts.py), adds notes or threaded comments where the case says and",
              "  saves an .xlsx copy; accounts recorded as anonymous",
              "  (capture/identity.py)"]  # fmt: skip
    return apply_job.read(SUITE, "capture/add_parts.py", method, job, result, WINDOWS_CASES,
                          records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/add_parts.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built = bases(CONTAINER)
    lines = []
    try:
        for k, (case, statements) in enumerate(CASES.items()):
            src, out = CONTAINER / f"xlio_add_in{k}.xlsx", CONTAINER / f"xlio_add_out{k}.xlsx"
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
        f"# suite: {SUITE} (capture/add_parts.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's base built by "
        "capture/add_parts.py, notes added through AppleScript (style_apply.applescript) where the "
        "case says, and the workbook saved; accounts recorded as anonymous (capture/identity.py)",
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
