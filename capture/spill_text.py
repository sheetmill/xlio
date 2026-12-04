"""How Excel saves the text an array formula fills: the cell type and the shared strings.

    uv run python -m capture.spill_text mac                     # tests/captures/spill_text.tsv
    uv run python -m capture.spill_text write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.spill_text read JOB_DIR RESULT_DIR  # .../windows/spill_text.tsv

XlsxWriter builds one workbook (:func:`workbook`): ``alpha`` and ``beta`` as constants in A1 and
A2, so the shared strings hold them; dynamic arrays spilling a literal array of text (C1), text
joined to ``SEQUENCE`` (F1), a mix of text, a number, a boolean and an error (H1), and text the
shared strings already hold (M1); and a legacy array formula over K1:K3 with text results.
Excel opens it, computes the formulas and saves a copy (Mac: ``save_copy.applescript``;
Windows: the job's ``open`` and ``save_as``). Recorded: every cell of C1:O4 as written (its type,
formula and value), the shared strings' ``count`` and ``uniqueCount`` and each ``<si>``.
"""

from __future__ import annotations

import datetime
import io
import re
import tempfile
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version, save_copy

SUITE = "spill_text"
COLUMNS = ["case", "kind", "index", "xml"]
REFS = [f"{c}{r}" for r in range(1, 5) for c in "CDEFGHIJKLMNO"]
WINDOWS_CASES: dict[str, list[dict[str, object]]] = {"spill": []}  # open and save only


def workbook(path: Path) -> None:
    """The workbook Excel computes and saves.

    A literal array is wrapped in ``IF(TRUE, ...)``: XlsxWriter takes a formula that starts with
    ``{`` for an array formula in braces and drops them.
    """
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    ws.write("A1", "alpha")
    ws.write("A2", "beta")
    ws.write_dynamic_array_formula("C1:D2", '=IF(TRUE,{"x","y";"z","w"})')
    ws.write_dynamic_array_formula("F1:F3", '="t"&SEQUENCE(3)')
    ws.write_dynamic_array_formula("H1:I2", '=IF(TRUE,{"a",1;TRUE,#N/A})')
    ws.write_array_formula("K1:K3", '{="u"&ROW(K1:K3)}')
    ws.write_dynamic_array_formula("M1:M3", '=IF(TRUE,{"alpha";"beta";"gamma"})')
    wb.close()


def records(data: bytes) -> list[list[str]]:
    """(kind, index, xml): the cells of C1:O4 as written and the shared strings."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = z.namelist()
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        sst = z.read("xl/sharedStrings.xml").decode() if "xl/sharedStrings.xml" in names else ""
    out = []
    for ref in REFS:
        m = re.search(rf'<c r="{ref}"[^>]*?/>|<c r="{ref}"[^>]*?>.*?</c>', sheet, re.S)
        if m:
            out.append(["cell", ref, m[0]])
    head = re.search(r"<sst\b[^>]*>", sst)
    out.append(["sst", "", head[0] if head else "absent"])
    for k, si in enumerate(re.findall(r"<si>.*?</si>|<si/>", sst, re.S)):
        out.append(["si", str(k), si])
    return out


def mac() -> Path:
    """The Mac capture: ``tests/captures/spill_text.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built, saved = CONTAINER / "xlio_spill_built.xlsx", CONTAINER / "xlio_spill_saved.xlsx"
    try:
        workbook(built)
        saved.unlink(missing_ok=True)
        error = save_copy(built, saved)
        if error:
            lines = ["\t".join(["spill", "refused", "", error[:200]])]
        else:
            lines = ["\t".join(["spill", *r]) for r in records(saved.read_bytes())]
    finally:
        built.unlink(missing_ok=True)
        saved.unlink(missing_ok=True)
    head = [
        f"# suite: {SUITE} (capture/spill_text.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: XlsxWriter's workbook (capture/"
        "spill_text.py, workbook) opened by Excel, its formulas computed, and saved as a copy; "
        "the saved cells of C1:O4 and the shared strings",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder: the same workbook, opened and saved."""
    purpose = ("spill_text: open a workbook whose array formulas fill text, let Excel compute "
               "them, and save an .xlsx copy")  # fmt: skip
    with tempfile.TemporaryDirectory() as folder:
        base = Path(folder) / "spill.xlsx"
        workbook(base)
        return apply_job.write(job_id, out, purpose, WINDOWS_CASES, base)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/spill_text.tsv`` and its job."""
    method = ["method: the job beside this file opens the workbook capture/spill_text.py builds",
              "  through the object model, which computes its formulas, and saves an .xlsx copy,",
              "  read as the Mac capture is read"]  # fmt: skip
    return apply_job.read(SUITE, "capture/spill_text.py", method, job, result, WINDOWS_CASES,
                          records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
