"""How Excel adds and reuses style records when a format is applied to cells, then saved.

    uv run python -m capture.style_apply mac                     # tests/captures/style_apply.tsv
    uv run python -m capture.style_apply write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.style_apply read JOB_DIR RESULT_DIR  # .../windows/style_apply.tsv

The base is XlsxWriter's workbook (sheet ``Data``: A1 4.5 in the custom format ``#,##0.0``, A2
text in bold, A3 1 on a yellow fill, B2:C4 numbers without a format) as Excel saves it, written
to ``tests/files/excel/style_base.xlsx``. Each case (:data:`CASES`) opens a copy of that file,
applies formats through AppleScript (``style_apply.applescript``: number format, font, interior,
border, alignment, locked), and saves it. Recorded per case: every record of ``styles.xml`` as
Excel wrote it (``numFmt``, ``font``, ``fill``, ``border``, the cell formats ``xf``), in order,
each list's ``count``, and the style index ``s`` of the cells the cases touch.

The Windows job (``capture/apply_job.py``) makes the same changes to the same file through the
job format's ``format`` operation (:data:`WINDOWS_CASES`) and records the same columns.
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
from capture.fixtures import OUTPUT, strip
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version, save_copy

SUITE = "style_apply"
BASE = OUTPUT / "style_base.xlsx"
COLUMNS = ["case", "kind", "index", "xml"]
CELLS = ("A1", "A2", "A3", "B2", "B3", "C3")
LISTS = ("numFmts", "fonts", "fills", "borders", "cellStyleXfs", "cellXfs", "cellStyles", "dxfs")
RECORDS = {"numFmts": "numFmt", "fonts": "font", "fills": "fill", "borders": "border",
           "cellXfs": "xf"}  # fmt: skip


def _on(ref: str, what: str) -> str:
    return what.replace("CELL", f'range "{ref}" of active sheet')


def _bold(ref: str) -> str:
    return _on(ref, "set bold of font object of CELL to true")


def _fill(ref: str, rgb: str) -> str:
    return _on(ref, f"set color of interior object of CELL to {rgb}")


def _format(ref: str, code: str) -> str:
    return _on(ref, f'set number format of CELL to "{code}"')


CASES: dict[str, list[str]] = {
    "base": [],
    "numfmt new": [_format("B2", "0.000")],
    "numfmt twice": [_format("B2", "0.000"), _format("B3", "0.000")],
    "numfmt builtin": [_format("B2", "0.00%")],
    "numfmt existing": [_format("B2", "#,##0.0")],
    "bold": [_bold("B2")],
    "font color size": [_on("B2", "set color of font object of CELL to {255, 0, 0}"),
                        _on("B2", "set font size of font object of CELL to 14")],
    "fill red": [_fill("B2", "{255, 0, 0}")],
    "fill existing": [_fill("B2", "{255, 255, 0}")],
    "border bottom": [_on("B2", "set weight of (get border CELL which border edge bottom) "
                                "to border weight thin")],
    "align center": [_on("B2", "set horizontal alignment of CELL to horizontal align center")],
    "unlocked": [_on("B2", "set locked of CELL to false")],
    "combined": [_bold("B2"), _fill("B2", "{255, 0, 0}"), _format("B2", "0.000")],
    "two cells": [_bold("B2"), _bold("C3")],
    "restyle": [_fill("A2", "{255, 0, 0}")],
}  # fmt: skip


RED, YELLOW = 255, 255 + 256 * 255  # the job format's colors: r + 256 g + 65536 b


def _job(ref: str, **settings: object) -> dict[str, object]:
    return {"op": "format", "range": ref, **settings}


WINDOWS_CASES: dict[str, list[dict[str, object]]] = {
    "base": [],
    "numfmt new": [_job("B2", number_format="0.000")],
    "numfmt twice": [_job("B2", number_format="0.000"), _job("B3", number_format="0.000")],
    "numfmt builtin": [_job("B2", number_format="0.00%")],
    "numfmt existing": [_job("B2", number_format="#,##0.0")],
    "bold": [_job("B2", font={"bold": True})],
    "font color size": [_job("B2", font={"color": RED, "size": 14})],
    "fill red": [_job("B2", interior={"color": RED})],
    "fill existing": [_job("B2", interior={"color": YELLOW})],
    "border bottom": [_job("B2", borders={"bottom": {"line_style": 1, "weight": 2}})],
    "align center": [_job("B2", align={"horizontal": -4108})],
    "unlocked": [_job("B2", locked=False)],
    "combined": [_job("B2", font={"bold": True}, interior={"color": RED},
                      number_format="0.000")],
    "two cells": [_job("B2", font={"bold": True}), _job("C3", font={"bold": True})],
    "restyle": [_job("A2", interior={"color": RED})],
}  # fmt: skip
"""The Mac cases made through the job format: a thin line is weight 2 (xlThin), centered -4108."""


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("style_apply: open a workbook Excel saved, apply formats to cells (number format, "
               "font, interior, border, alignment, locked) and save an .xlsx copy")  # fmt: skip
    return apply_job.write(job_id, out, purpose, WINDOWS_CASES, BASE)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/style_apply.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of tests/files/excel/style_base.xlsx",
              "  per case through the object model, applies formats (format) and saves an .xlsx",
              "  copy, read as the Mac capture is read"]  # fmt: skip
    return apply_job.read(SUITE, "capture/style_apply.py", method, job, result, WINDOWS_CASES,
                          records)  # fmt: skip


def base_workbook(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    ws.write("A1", 4.5, wb.add_format({"num_format": "#,##0.0"}))
    ws.write("A2", "text", wb.add_format({"bold": True}))
    ws.write("A3", 1, wb.add_format({"bg_color": "#FFFF00", "pattern": 1}))
    for r in range(1, 4):
        ws.write_row(r, 1, [r * 10, r * 100])
    wb.close()


def records(data: bytes) -> list[list[str]]:
    """(kind, index, xml) of a saved workbook's style records and the cells' style indexes."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        styles = z.read("xl/styles.xml").decode()
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    out = []
    for name in LISTS:
        m = re.search(rf"<{name}\b([^>]*?)(/>|>(.*?)</{name}>)", styles, re.S)
        count = re.search(r'count="(\d+)"', m[1]) if m else None
        out.append(["count", name, count[1] if count else ("absent" if m is None else "")])
        if m is None or name not in RECORDS or m[3] is None:
            continue
        tag = RECORDS[name]
        found = re.findall(rf"<{tag}\b[^>]*?/>|<{tag}\b[^>]*?>.*?</{tag}>", m[3], re.S)
        out += [[tag, str(k), xml] for k, xml in enumerate(found)]
    for ref in CELLS:
        c = re.search(rf'<c r="{ref}"([^>]*)', sheet)
        s = re.search(r'\bs="(\d+)"', c[1]) if c else None
        out.append(["cell", ref, s[1] if s else ("" if c else "absent")])
    return out


def mac() -> Path:
    """The Mac capture: ``tests/captures/style_apply.tsv``, and the base fixture."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built, saved = CONTAINER / "xlio_style_built.xlsx", CONTAINER / "xlio_style_base.xlsx"
    lines = []
    try:
        base_workbook(built)
        error = save_copy(built, saved)
        if error:
            raise SystemExit(f"Excel did not save the base: {error}")
        BASE.write_bytes(strip(saved.read_bytes()))
        for k, (case, statements) in enumerate(CASES.items()):
            src, out = CONTAINER / f"xlio_style_in{k}.xlsx", CONTAINER / f"xlio_style_out{k}.xlsx"
            src.write_bytes(saved.read_bytes())
            out.unlink(missing_ok=True)
            try:
                run = subprocess.run(
                    ["osascript", str(HERE / "style_apply.applescript"), str(src), str(out),
                     *statements],
                    capture_output=True, text=True, check=False, timeout=int(TIME_LIMIT),
                )  # fmt: skip
                if run.returncode != 0 or not out.exists():
                    said = re.search(r"error: (.*)", run.stderr)
                    lines.append("\t".join([case, "refused", "", (said[1] if said else "")[:200]]))
                else:
                    lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
            finally:
                src.unlink(missing_ok=True)
                out.unlink(missing_ok=True)
            print(case, flush=True)
    finally:
        built.unlink(missing_ok=True)
        saved.unlink(missing_ok=True)
    head = [
        f"# suite: {SUITE} (capture/style_apply.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: the base saved by Excel, each case's "
        "formats applied through AppleScript (style_apply.applescript) and the workbook saved; the "
        "saved styles.xml's records as written, in order, and the touched cells' s",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
