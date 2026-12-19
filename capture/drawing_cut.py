"""Which drawings a block of cells cut within its sheet takes along, and how Excel writes them.

    uv run python -m capture.drawing_cut write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.drawing_cut read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.drawing_cut mac                      # <suite>_mac.tsv

The workbook (``tests/files/drawings/drawing_cut_base.xlsx``): a sheet ``Data`` with nine objects
(``OBJECTS``), each exactly over ``D3:F8`` of its own twenty rows: a picture as Excel inserts one
(it moves with its cells), one that moves and sizes with them, one fixed to the sheet, one anchored
to a single cell; a rectangle, a text box, a fixed rectangle, a group of two rectangles and a
chart. Columns W to AA are wide, and rows 201 to 380 tall. Each case (``CASES``) cuts the same block
of every band, through the object model, to the same place beside it (``wide``, ``tall``: where
lines have other sizes), and saves. Recorded: the sheet's drawing part, whole. Nothing here drives
Excel unless told to.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path
from typing import Any

from capture import cli, drawing_books

SUITE = "drawing_cut"
BOOK = drawing_books.FILES / "drawing_cut_base.xlsx"
COLUMNS = "kind\tvalue"
# each object: its name, its anchor's kind and editAs, and what it is
OBJECTS: list[tuple[str, str, str, str]] = [
    ("Picture", "twoCell", "oneCell", "pic"),
    ("Picture sized", "twoCell", "", "pic"),
    ("Picture fixed", "twoCell", "absolute", "pic"),
    ("Picture one", "oneCell", "", "pic"),
    ("Rectangle", "twoCell", "", "rect"),
    ("Text box", "twoCell", "", "text"),
    ("Rectangle fixed", "twoCell", "absolute", "rect"),
    ("Group", "twoCell", "", "group"),
    ("Chart", "twoCell", "", "chart"),
]
BAND = 20
# case: the block's first and last cells in the first band, and where it goes there
CASES: dict[str, tuple[str, str, str] | None] = {
    "none": None,
    "around": ("C2", "G9", "L2"),
    "exact": ("D3", "F8", "L3"),
    "one_less": ("E4", "E7", "L4"),
    "one_less_start": ("E4", "F8", "L4"),
    "two_less": ("D3", "F6", "L3"),
    "two_less_start": ("D5", "F8", "L5"),
    "corner": ("D3", "D3", "L3"),
    "middle": ("E5", "E6", "L5"),
    "touching": ("G9", "H11", "L9"),
    "wide": ("C2", "G9", "W2"),
    "tall": ("C2", "G9", "C202"),
    "down_less": ("C2", "G9", "C4"),
}


def blocks(case: str) -> list[tuple[str, str]]:
    """Each band's block and where it goes."""
    given = CASES[case]
    if given is None:
        return []

    def down(cell: str, rows: int) -> str:
        found = re.fullmatch(r"([A-Z]+)(\d+)", cell)
        assert found is not None
        return f"{found[1]}{int(found[2]) + rows}"

    first, last, to = given
    return [(f"{down(first, BAND * k)}:{down(last, BAND * k)}", down(to, BAND * k))
            for k in range(len(OBJECTS))]  # fmt: skip


def rows(case: str, path: Path) -> list[str]:
    """The saved workbook's drawing part, on one line."""
    with zipfile.ZipFile(path) as z:
        xml = z.read("xl/drawings/drawing1.xml").decode()
    return ["drawing\t" + re.sub(r"[\r\n]+", " ", xml).strip()]


def workbooks() -> list[Any]:
    """The Windows job's workbooks."""
    steps = {
        case: [{"op": "cut_range", "range": f"Data!{block}", "destination": f"Data!{to}"}
               for block, to in blocks(case)]
        for case in CASES
    }  # fmt: skip
    return drawing_books.workbooks(steps, lambda _: BOOK.name)


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = f"{SUITE}: which drawings a block cut within a sheet takes along"
    return drawing_books.write(job_id, out, purpose, workbooks(), [BOOK])


def windows_read(job: Path, result: Path) -> Path:
    """The Windows job's result, recorded."""
    return drawing_books.read(SUITE, COLUMNS, list(CASES), rows, job, result)


def mac() -> Path:
    """The Mac capture."""
    sheet = 'worksheet "Data" of active workbook'

    def change(case: str) -> None:
        for block, to in blocks(case):
            drawing_books.tell(f'cut range (range "{block}" of {sheet})')
            drawing_books.tell(f'paste worksheet ({sheet}) destination (range "{to}" of {sheet})')

    return drawing_books.mac(
        SUITE, COLUMNS, list(CASES), lambda _: BOOK.read_bytes(), change, rows,
        f"a block of each band of {BOOK.name} cut and pasted on its sheet through AppleScript",
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
