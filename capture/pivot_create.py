"""What Excel writes when it makes a pivot table: its name, parts and defaults.

    uv run python -m capture.pivot_create write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_create read JOB_DIR RESULT_DIR  # windows/pivot_create.tsv

Windows only: Excel for Mac's AppleScript makes no pivot table. Each case's base is
``capture/pivot_refresh.py``'s (``basic``, or ``fmt`` for dates), and the pivot table is made by
the object model as Excel's Insert > PivotTable records it (the job format's ``pivot_table``,
without a name) or by keys through the Insert > PivotTable dialog (``press_keys``: Alt, N, V, T,
then Enter, which puts an empty pivot table on a new sheet), operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md.
Cases: one table without a name; two tables from the same range; a date field on the rows; the
dialog's empty table. Recorded per case: the workbook's sheets and ``pivotCaches``, its
relationships, the content types' pivot entries, each pivot part whole (``refreshedDate`` and
``refreshedBy`` blanked) and each sheet's relationships to them.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_refresh
from capture.clear_ops import _one_line
from capture.pivot_load import anonymous

SUITE = "pivot_create"


def _build(destination: str, **fields: object) -> dict[str, object]:
    values = [{"field": "Amount", "function": "sum"}]
    return {"op": "pivot_table", "source": "Data!A1:D9", "destination": destination,
            "rows": ["Region"], "values": values, **fields}  # fmt: skip


CASES: dict[str, tuple[str, list[dict[str, object]]]] = {
    "unnamed": ("basic", [_build("Pivot!A3", columns=["Product"])]),
    "two": ("basic", [_build("Pivot!A3"), _build("Pivot!H3")]),
    "dates": ("fmt", [{"op": "pivot_table", "source": "Data!A1:B5", "destination": "Pivot!A3",
                       "rows": ["Dt"], "values": [{"field": "Amount", "function": "sum"}]}]),
    "dialog": ("basic", [{"op": "press_keys", "sheet": "Data", "select": "Data!A1:D9", "keys": [
        {"key": "alt"}, {"wait": 1}, "n", {"wait": 1}, "v", {"wait": 1}, "t", {"wait": 3},
        {"key": "enter"}, {"wait": 4}]}]),
}  # fmt: skip


def bases(folder: Path) -> dict[str, Path]:
    built = pivot_refresh.bases(folder)
    return {case: built[base] for case, (base, _) in CASES.items()}


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: steps for case, (_, steps) in CASES.items()}


def records(data: bytes) -> list[list[str]]:
    """The workbook's pivot entries and every pivot part, whole."""
    out = []
    with zipfile.ZipFile(io.BytesIO(anonymous(data))) as z:
        names = z.namelist()
        book = z.read("xl/workbook.xml").decode()
        for tag in ("sheets", "pivotCaches", "extLst"):
            m = re.search(rf"<{tag}\b.*?</{tag}>", book, re.S)
            out.append(["book", tag, _one_line(m[0]) if m else "absent"])
        out.append(["book", "rels", _one_line(z.read("xl/_rels/workbook.xml.rels").decode())])
        types = z.read("[Content_Types].xml").decode()
        out.append(["types", "pivot", " ".join(re.findall(r"<Override [^>]*pivot[^>]*/>", types))])
        for name in sorted(names):
            if "pivot" in name.lower() or re.fullmatch(r"xl/worksheets/_rels/.*", name):
                text = z.read(name).decode()
                text = re.sub(r'\brefreshedDate="[^"]*"', 'refreshedDate="*"', text)
                out.append(["part", name, _one_line(text)])
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, make pivot tables by the object model or by the Insert > "
        "PivotTable dialog's keys, and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_create.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_refresh.py), makes pivot tables (pivot_table, or press_keys through",
        "  the Insert > PivotTable dialog) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_create.py", method, job, result, _steps(), records)


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
