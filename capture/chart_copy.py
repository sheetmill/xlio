"""What Excel writes when charts are copied with their sheet, or copied or moved with a block.

    uv run python -m capture.chart_copy write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.chart_copy read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.chart_copy mac                      # <suite>_mac.tsv

The workbook (``tests/files/drawings/chart_copy_base.xlsx``): sheets ``Data`` and ``Other``, each
with its data. ``Data`` shows ``Own`` (its own cells, its title a cell of the sheet), ``Chart 2``
(the other sheet's cells) and ``Chart 3`` (a series of each sheet); ``Other`` shows ``Chart 1``
(``Data``'s cells). Each case (``CASES``) copies a sheet (``copy_sheet``; AppleScript's ``copy
worksheet``), or copies or cuts a block holding a chart, its data, both or the chart's corner alone
(``copy_range``, ``cut_range``; ``copy range``, ``cut range``), and saves. Recorded: the sheets'
names, and every drawing, chart and relationship part of them, whole. Nothing here drives Excel
unless told to.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Any

from capture import cli, drawing_books

SUITE = "chart_copy"
BOOK = drawing_books.FILES / "chart_copy_base.xlsx"
COLUMNS = "kind\tpart\tvalue"
# case: its acts: ("sheet", source, after), ("copy" or "cut", block, destination)
CASES: dict[str, list[tuple[str, str, str]]] = {
    "none": [],
    "sheet_data": [("sheet", "Data", "Other")],
    "sheet_other": [("sheet", "Other", "Other")],
    "sheet_twice": [("sheet", "Data", "Other"), ("sheet", "Data", "Other")],
    "copy_both": [("copy", "Data!A1:M18", "Data!A60")],
    "copy_chart": [("copy", "Data!E1:M18", "Data!P1")],
    "copy_corner": [("copy", "Data!E1:G6", "Data!P1")],
    "copy_both_across": [("copy", "Data!A1:M18", "Other!P30")],
    "copy_chart_across": [("copy", "Data!E1:M18", "Other!P30")],
    "copy_far_across": [("copy", "Data!E19:M36", "Other!P30")],
    "copy_data": [("copy", "Data!A1:C8", "Data!A60")],
    "cut_both": [("cut", "Data!A1:M18", "Data!A60")],
    "cut_chart": [("cut", "Data!E1:M18", "Data!P1")],
    "cut_both_across": [("cut", "Data!A1:M18", "Other!P30")],
    "cut_chart_across": [("cut", "Data!E1:M18", "Other!P30")],
}


def _windows(act: tuple[str, str, str]) -> dict[str, Any]:
    kind, source, to = act
    if kind == "sheet":
        return {"op": "copy_sheet", "sheet": source, "after": to}
    return {"op": f"{kind}_range", "range": source, "destination": to}


def _mac(act: tuple[str, str, str]) -> list[str]:
    kind, source, to = act
    if kind == "sheet":
        return [f'copy worksheet (worksheet "{source}" of active workbook) after '
                f'(worksheet "{to}" of active workbook)']  # fmt: skip
    (s_sheet, s_ref), (d_sheet, d_ref) = source.split("!"), to.split("!")
    s_ws, d_ws = (f'worksheet "{s}" of active workbook' for s in (s_sheet, d_sheet))
    if kind == "copy":
        return [f'copy range (range "{s_ref}" of {s_ws}) destination (range "{d_ref}" of {d_ws})']
    return [f'cut range (range "{s_ref}" of {s_ws})',
            f'paste worksheet ({d_ws}) destination (range "{d_ref}" of {d_ws})']  # fmt: skip


def rows(case: str, path: Path) -> list[str]:
    """The sheets' names, then each chart, drawing and relationship part, on one line."""
    with zipfile.ZipFile(path) as z:
        names = re.findall(r'<sheet name="([^"]+)"', z.read("xl/workbook.xml").decode())
        parts = sorted(n for n in z.namelist() if re.match(r"xl/(charts|drawings)/", n)
                       or re.match(r"xl/worksheets/_rels/", n))  # fmt: skip
        return ["sheets\t\t" + " ".join(names)] + [
            f"part\t{n}\t" + re.sub(r"[\r\n]+", " ", z.read(n).decode()).strip() for n in parts
        ]


def workbooks() -> list[Any]:
    """The Windows job's workbooks."""
    steps = {case: [_windows(a) for a in acts] for case, acts in CASES.items()}
    return drawing_books.workbooks(steps, lambda _: BOOK.name)


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = f"{SUITE}: charts copied with a sheet, copied or moved with a block"
    return drawing_books.write(job_id, out, purpose, workbooks(), [BOOK])


def windows_read(job: Path, result: Path) -> Path:
    """The Windows job's result, recorded."""
    return drawing_books.read(SUITE, COLUMNS, list(CASES), rows, job, result)


def mac() -> Path:
    """The Mac capture."""

    def change(case: str) -> None:
        for act in CASES[case]:
            for statement in _mac(act):
                drawing_books.tell(statement)

    return drawing_books.mac(
        SUITE, COLUMNS, list(CASES), lambda _: BOOK.read_bytes(), change, rows,
        f"a sheet of {BOOK.name} copied, or a block of it copied or cut, through AppleScript",
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
