"""What Excel writes moving a pivot table, and renaming one.

    uv run python -m capture.pivot_moved write JOB_ID OUT_DIR     # Windows: the moves
    uv run python -m capture.pivot_moved read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_moved mac                      # <suite>.tsv: moves and names

``MOVES``: a table Excel built is cut with its page fields and pasted elsewhere, beside itself,
over its own place, higher, and to another sheet, as Move PivotTable moves it: on Windows by the
job's ``cut_range``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript (cut range, paste worksheet). The tables have page fields, formats
of their own, no style, a slicer, or merged labels (refreshed first). ``NAMES`` (Mac): a table's
name set through AppleScript, alone, beside a slicer, and beside another table of the workbook. An
``.xlsx`` copy is saved, without a refresh. Recorded per case: the pivot, slicer and workbook
parts' entries and every sheet's cells but the source's, each cell's format and borders resolved,
its columns' widths and its merges.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import xlio
from capture import (
    apply_job,
    cli,
    pivot_changes,
    pivot_no_style,
    pivot_options,
    pivot_refresh,
    pivot_tabular,
    pivot_totals,
)
from capture.clear_ops import _one_line

SUITE = "pivot_moved"
FILES = pivot_changes.FILES
# case: (its base, the range cut, where it is pasted)
MOVES: dict[str, tuple[str, str, str]] = {
    "right": ("r1", "Pivot!A3:D19", "Pivot!H5"),
    "over": ("r1", "Pivot!A3:D19", "Pivot!B6"),
    "down": ("r1", "Pivot!A3:D19", "Pivot!A30"),
    "top": ("r1", "Pivot!A3:D19", "Pivot!F1"),
    "sheet": ("r1", "Pivot!A3:D19", "Data!M3"),
    "two_values": ("rc", "Pivot!A3:G20", "Pivot!K3"),
    "formats": ("fmt", "Pivot!A3:D19", "Pivot!H5"),
    "no_style": ("none", "Pivot!A3:D19", "Pivot!H5"),
    "merged": ("merged", "Pivot!A3:E19", "Pivot!H5"),
    "page": ("page", "Pivot!A1:D8", "Pivot!H5"),
    "page_sheet": ("page", "Pivot!A1:D8", "Data!M3"),
    "slicer": ("slicer", "Pivot!A3:B5", "Pivot!H5"),
    "slicer_sheet": ("slicer", "Pivot!A3:B5", "Data!M3"),
}
NAMES = {"name": "r1", "name_slicer": "slicer", "name_shared": "shared"}
CASES = [*MOVES, *NAMES]


def _edit(data: bytes, change: tuple[str, str]) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                text, n = re.subn(*change, body.decode("utf-8"), count=1)
                assert n == 1
                body = text.encode("utf-8")
            dst.writestr(info, body)
    return out.getvalue()


def _base(case: str) -> bytes:
    name = MOVES[case][0] if case in MOVES else NAMES[case]
    if name == "fmt":
        return pivot_changes._formats((pivot_options.FILES / "r1.xlsx").read_bytes())
    if name == "none":
        data = (pivot_options.FILES / "r1.xlsx").read_bytes()
        return _edit(data, (r'(<pivotTableStyleInfo\b[^>]*?)\sname="[^"]*"', r"\1"))
    if name == "merged":
        data = pivot_tabular.tabular((pivot_options.FILES / "r1.xlsx").read_bytes())
        return _edit(data, (r"<pivotTableDefinition ", '<pivotTableDefinition mergeItem="1" '))
    if name in ("r1", "rc"):
        return (pivot_options.FILES / f"{name}.xlsx").read_bytes()
    return (FILES / f"{pivot_changes.BASES[name]}.xlsx").read_bytes()


def records(data: bytes) -> list[list[str]]:
    """The pivot and slicer parts, the sheets' relationships, and the cells but the source's."""
    out = []
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        for name in sorted(z.namelist()):
            if re.match(r"xl/(pivotTables/pivotTable|slicerCaches/|worksheets/_rels/)", name):
                out.append(["part", name, _one_line(z.read(name).decode("utf-8"))])
    edges = pivot_no_style.borders(data)
    with xlio.open(io.BytesIO(data)) as book:
        for sheet in book:
            for column in sheet.columns:
                out.append(["column", f"{sheet.name}!{column.min}:{column.max}",
                            f"{column.width}", str(column.style)])  # fmt: skip
            for merge in sheet.merges:
                out.append(["merge", f"{sheet.name}!{merge}"])
            for cell in sheet.cells():
                if sheet.name == "Data" and cell.column <= 5:
                    continue
                xf = re.sub(r'\s(?:fontId|fillId|borderId|xfId)="\d+"', "",
                            pivot_refresh._xf(data, cell.style))  # fmt: skip
                out.append(["cell", f"{sheet.name}!{cell.column},{cell.row}", repr(cell.value),
                            xf, edges[cell.style]])  # fmt: skip
    return out


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in MOVES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    out: dict[str, list[dict[str, object]]] = {}
    for case, (base, area, to) in MOVES.items():
        refresh = [{"op": "refresh_pivot", "pivot": "PT"}] if base == "merged" else []
        out[case] = [*refresh, {"op": "cut_range", "range": area, "destination": to}]
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook with a pivot table, cut the table's whole range and paste it "
        "elsewhere, and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_moved.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_moved.py from a table Excel built), cuts the pivot table's range",
        "  with its page fields to another place (cut_range) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_moved.py", method, job, result, _steps(),
                          records)  # fmt: skip


def _script(case: str) -> str:
    """The case's AppleScript on the workbook ``wb``."""
    if case in NAMES:
        return 'set name of pivot table "PT" of worksheet "Pivot" of wb to "Renamed"\n'
    (sheet, area), (to, cell) = (x.split("!") for x in MOVES[case][1:])
    refresh = 'refresh table (pivot table "PT" of worksheet "Pivot" of wb)\n'
    move = (f'cut range range "{area}" of worksheet "{sheet}" of wb\n'
            f'paste worksheet worksheet "{to}" of wb destination range "{cell}" of worksheet '
            f'"{to}" of wb\n')  # fmt: skip
    return (refresh if MOVES[case][0] == "merged" else "") + move


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_moved.tsv``."""
    method = (
        "each case's base (written by capture/pivot_moved.py from a table Excel for Windows "
        "built) opened, the pivot table's range cut and pasted elsewhere, or its name set, "
        "through AppleScript, and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_moved.py", CASES, _base,
                                      lambda _: None, method, records, body=_script)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
