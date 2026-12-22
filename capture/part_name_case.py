"""Part names that differ only in case from what the relationships and content types give.

    uv run python -m capture.part_name_case write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.part_name_case read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.part_name_case mac                      # <suite>.tsv

The base (``base``, written by XlsxWriter): sheet ``Data`` with a text (a shared string), a
number in a bold cell format and a formula. Each case (``CASES``) writes the base again with one
name in another case than the package's other references to it: the sheet's archive entry
(``xl/worksheets/Sheet1.xml`` where the workbook's relationship and the content types say
``sheet1.xml``), the relationship's target instead, the content type's part name instead, the
shared strings' and the styles' archive entries, and the workbook part's own entry (``_rels/.rels``
saying ``xl/workbook.xml``). Each copy is opened and saved by Excel, nothing else done (Windows:
the job format's ``open`` and ``save_as``; the Mac: AppleScript's ``open workbook`` and ``save
workbook as``, alerts off, so that a file Excel would repair fails to open). Recorded per case:
the saved copy's part names, and each cell of ``Data`` as xlio reads it (its value, and whether
its font is bold); or the refusal. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import datetime
import io
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture.chart_template import _close, _open, _run
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _quoted

SUITE = "part_name_case"
# case: the archive entry renamed (old, new), and the text replaced in the named part (part, old,
# new)
CASES: dict[str, tuple[tuple[str, str] | None, tuple[str, bytes, bytes] | None]] = {
    "plain": (None, None),
    "sheet_entry": (("xl/worksheets/sheet1.xml", "xl/worksheets/Sheet1.xml"), None),
    "sheet_target": (None, ("xl/_rels/workbook.xml.rels", b'Target="worksheets/sheet1.xml"',
                            b'Target="worksheets/SHEET1.xml"')),
    "sheet_content_type": (None, ("[Content_Types].xml", b'PartName="/xl/worksheets/sheet1.xml"',
                                  b'PartName="/xl/worksheets/Sheet1.xml"')),
    "strings_entry": (("xl/sharedStrings.xml", "xl/SharedStrings.xml"), None),
    "styles_entry": (("xl/styles.xml", "xl/Styles.xml"), None),
    "workbook_entry": (("xl/workbook.xml", "xl/Workbook.xml"), None),
}  # fmt: skip


def plain() -> bytes:
    """The base as XlsxWriter writes it."""
    import xlsxwriter  # type: ignore[import-untyped]

    out = io.BytesIO()
    wb = xlsxwriter.Workbook(out, {"in_memory": True})
    sheet = wb.add_worksheet("Data")
    sheet.write("A1", "North")
    sheet.write("A2", 42, wb.add_format({"bold": True}))
    sheet.write_formula("A3", "=A2*2", None, 84)
    wb.close()
    return out.getvalue()


def base(case: str) -> bytes:
    """The case's workbook: the base with one name in another case."""
    renamed, replaced = CASES[case]
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(plain())) as z, zipfile.ZipFile(out, "w") as w:
        names = z.namelist()
        if renamed is not None and renamed[0] not in names:
            raise SystemExit(f"{case}: the base has no {renamed[0]}")
        for info in z.infolist():
            body = z.read(info)
            if replaced is not None and info.filename == replaced[0]:
                if replaced[1] not in body:
                    raise SystemExit(f"{case}: {replaced[0]} holds no {replaced[1]!r}")
                body = body.replace(replaced[1], replaced[2])
            name = renamed[1] if renamed is not None and info.filename == renamed[0] else None
            w.writestr(name or info.filename, body, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()


def records(data: bytes) -> list[list[str]]:
    """The saved copy's part names, and its sheet's cells as xlio reads them."""
    import xlio

    with zipfile.ZipFile(io.BytesIO(data)) as z:
        rows = [["name", n, ""] for n in sorted(z.namelist())]
    with xlio.open(io.BytesIO(data)) as book:
        sheet = book["Data"]
        for cell in sheet.cells():
            fmt = book.styles.cell_format(cell.style) if cell.style is not None else None
            bold = fmt.font.bold if fmt is not None and fmt.font is not None else None
            formula = cell.formula.text if cell.formula is not None else ""
            rows.append(["cell", f"{cell.row},{cell.column}",
                         f"{cell.type} {cell.value!r} ={formula} bold={bold}"])  # fmt: skip
    return rows


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [] for case in CASES}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = f"{SUITE}: open and save packages whose part names differ in case"
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    bases = {}
    for case in CASES:
        path = folder / f"{case}.xlsx"
        path.write_bytes(base(case))
        bases[case] = path
    return apply_job.write(job_id, out, purpose, _steps(), bases)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/part_name_case.tsv`` and its job."""
    method = [
        "method: the job beside this file opens each case's workbook",
        "  (capture/part_name_case.py) and saves an .xlsx copy, nothing else done",
    ]
    return apply_job.read(SUITE, "capture/part_name_case.py", method, job, result, _steps(),
                          records, refusals=True)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/part_name_case.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, case in enumerate(CASES):
        src = CONTAINER / f"xlio_{SUITE}_in{k}.xlsx"
        out = CONTAINER / f"xlio_{SUITE}_out{k}.xlsx"
        src.write_bytes(base(case))
        out.unlink(missing_ok=True)
        try:
            _open(src, "A1")
            _run(
                'tell application "Microsoft Excel" to save workbook as active workbook '
                f"filename {_quoted(str(out))} file format workbook normal file format"
            )
            lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
        except RuntimeError as e:
            lines.append("\t".join([case, "refused", "", _one_line(str(e))[:300]]))
        finally:
            _close(src, out)
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
    method = (
        "each case's workbook (capture/part_name_case.py) opened through AppleScript with alerts "
        "off and saved as an .xlsx copy, nothing else done"
    )
    head = [f"# suite: {SUITE} (capture/part_name_case.py mac); "
            f"Excel {excel_version()} for Mac, en_US",
            edition_line(), f"# captured: {datetime.date.today()}; method: {method}",
            "case\tkind\tindex\txml"]  # fmt: skip
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
