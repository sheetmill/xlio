"""How Excel writes a merge over a dynamic array's spill, or refuses one over an array formula.

    uv run python -m capture.spill_merge mac                      # tests/captures/spill_merge.tsv
    uv run python -m capture.spill_merge write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.spill_merge read JOB_DIR RESULT_DIR  # .../windows/spill_merge.tsv

The base (:func:`base`, written by XlsxWriter and computed by Excel when it opens it) holds on
sheet ``Data`` numbers in D2:E4, a dynamic-array formula spilling over L2:L4 (``=D2:D4*10``) and
one over P2:Q3 (``=D2:E3*1``), array formulas entered as such (Ctrl+Shift+Enter) in G2:G4 and in
the one cell J2, and formulas reading the spill (N3 ``=SUM(L2:L4)``, N4 ``=L3``). Each case
(:data:`CASES`) merges one range of ``Data`` in a copy of it, alerts off, and saves it (Windows:
the job's ``merge``, operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md;
the Mac: AppleScript's ``merge``, through ``style_apply.applescript``). Recorded per case: each
cell of :data:`REFS` as written, the ``mergeCells`` element, whether the package holds a
metadata part (the dynamic arrays' ``cm``), and each rich value and rich value structure (the
errors behind a cell's ``vm``); a merge Excel refuses is recorded ``refused``.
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
from capture.fixtures import strip
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, TIME_LIMIT, excel_version

SUITE = "spill_merge"
HERE = Path(__file__).resolve().parent
COLUMNS = ["case", "kind", "index", "xml"]
CASES: dict[str, str] = {
    "base": "",  # opened and saved: the spills as Excel writes them
    "spill_whole": "L2:L4",  # the anchor at the top left, the whole spill
    "spill_inside": "L3:L4",  # spilled cells only
    "spill_part": "L2:L3",  # the anchor and part of its spill
    "spill_wide": "L2:M4",  # the anchor at the top left, the spill and cells beside it
    "spill_not_top": "K2:L2",  # the anchor inside, an empty cell at the top left
    "spill_2d_whole": "P2:Q3",  # a spill of two columns, whole
    "spill_2d_row": "P2:Q2",  # its anchor and the rest of its first row
    "array_whole": "G2:G4",  # an array formula entered as such, whole
    "array_part": "G3:G4",  # part of it
    "array_single": "J2:K2",  # one of a single cell, with the cell beside it
}
REFS = [f"{c}{r}" for r in range(1, 6) for c in "GJKLMNPQ"]


def base() -> bytes:
    """The base workbook, as XlsxWriter writes it."""
    import xlsxwriter  # a development dependency

    out = io.BytesIO()
    book = xlsxwriter.Workbook(out, {"in_memory": True})
    sheet = book.add_worksheet("Data")
    for k, (d, e) in enumerate(((1, 4), (2, 5), (3, 6))):
        sheet.write_number(1 + k, 3, d)
        sheet.write_number(1 + k, 4, e)
    sheet.write_dynamic_array_formula("L2:L4", "=D2:D4*10")
    sheet.write_dynamic_array_formula("P2:Q3", "=D2:E3*1")
    sheet.write_array_formula("G2:G4", "{=D2:D4*2}")
    sheet.write_array_formula("J2:J2", "{=SUM(D2:D4*2)}")
    sheet.write_formula("N3", "=SUM(L2:L4)")
    sheet.write_formula("N4", "=L3")
    book.close()
    return out.getvalue()


def records(data: bytes) -> list[list[str]]:
    """(kind, index, xml) of a saved workbook: the cells of :data:`REFS`, merges, metadata."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = z.namelist()
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    out = []
    for ref in REFS:
        m = re.search(rf'<c r="{ref}"[^>]*?/>|<c r="{ref}"[^>]*?>.*?</c>', sheet, re.S)
        out.append(["cell", ref, m[0] if m else "absent"])
    m = re.search(r"<mergeCells\b.*?</mergeCells>", sheet, re.S)
    out.append(["mergeCells", "", m[0] if m else "absent"])
    out.append(["metadata", "", "present" if "xl/metadata.xml" in names else "absent"])
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        for part, tag, kind in (
            ("xl/richData/rdrichvalue.xml", "rv", "richValue"),
            ("xl/richData/rdrichvaluestructure.xml", "s", "richStructure"),
        ):
            text = z.read(part).decode() if part in names else ""
            items = re.findall(rf"<{tag}\b.*?</{tag}>", text, re.S)
            out += [[kind, str(k), item] for k, item in enumerate(items)]
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: ([{"op": "merge", "range": f"Data!{ref}"}] if ref else [])
            for case, ref in CASES.items()}  # fmt: skip


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    path = out / f"{job_id}.base.xlsx"
    out.mkdir(parents=True, exist_ok=True)
    path.write_bytes(base())
    purpose = f"{SUITE}: open a workbook with array formulas, merge a range, save an .xlsx copy"
    return apply_job.write(job_id, out, purpose, _steps(), path)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/spill_merge.tsv``, its job, and the base as Excel saved it
    (``tests/files/spill_merge/base.xlsx``, stripped)."""
    method = [
        "method: the job beside this file opens a copy of the base (written by",
        "  capture/spill_merge.py), merges the case's range (merge) and saves an .xlsx copy",
    ]
    kept = Path(__file__).resolve().parent.parent / "tests" / "files" / "spill_merge" / "base.xlsx"
    kept.parent.mkdir(parents=True, exist_ok=True)
    kept.write_bytes(strip((result / "artifacts" / "case00.saved.xlsx").read_bytes()))
    return apply_job.read(SUITE, "capture/spill_merge.py", method, job, result, _steps(), records,
                          refusals=True)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/spill_merge.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    data = base()
    lines = []
    for k, (case, ref) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_spill_in{k}.xlsx", CONTAINER / f"xlio_spill_out{k}.xlsx"
        src.write_bytes(data)
        out.unlink(missing_ok=True)
        statement = [f'merge range "{ref}" of worksheet "Data" of active workbook'] if ref else []
        try:
            run = subprocess.run(
                ["osascript", str(HERE / "style_apply.applescript"), str(src), str(out),
                 *statement],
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
    head = [
        f"# suite: {SUITE} (capture/spill_merge.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: the base (written by "
        "capture/spill_merge.py) opened, the case's range merged through AppleScript "
        "(style_apply.applescript) and the workbook saved; the cells, merges and metadata part",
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
