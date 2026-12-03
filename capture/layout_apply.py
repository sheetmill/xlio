"""How Excel writes row and column formats, widths, heights and merges it applies, then saves.

    uv run python -m capture.layout_apply mac    # tests/captures/layout_apply.tsv

Each case (:data:`CASES`) opens a copy of ``tests/files/excel/style_base.xlsx`` (Excel saved it:
A1:A3 formatted, B2:C4 numbers), applies a change through AppleScript (``style_apply.applescript``),
and saves it: a bold column or row, with cells or without; a column width in characters; a hidden
column or row, and a width or height of 0; a row height; a larger font left for Excel to fit its
row; a merge, and a merge undone. Recorded per case: the sheet's ``sheetFormatPr`` and ``cols``
elements, every row's start tag, every cell of A1:E6 as written, the ``mergeCells`` element, and
``styles.xml``'s records and counts as in ``style_apply``.
"""

from __future__ import annotations

import datetime
import io
import re
import subprocess
import zipfile
from pathlib import Path

from capture import cli
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version
from capture.style_apply import BASE
from capture.style_apply import records as style_records

SUITE = "layout_apply"
COLUMNS = ["case", "kind", "index", "xml"]
REFS = [f"{c}{r}" for r in range(1, 7) for c in "ABCDE"]


def _set(target: str, what: str) -> str:
    where = 'range "' + target + '" of active sheet'
    return "set " + what.replace("X", where)


CASES: dict[str, list[str]] = {
    "base": [],
    "col style": [_set("B:B", "bold of font object of X to true")],
    "col style empty": [_set("E:E", "bold of font object of X to true")],
    "row style": [_set("3:3", "bold of font object of X to true")],
    "row style empty": [_set("6:6", "bold of font object of X to true")],
    "col width": [_set("B:B", "column width of X to 20")],
    "col width two": [_set("D:E", "column width of X to 15")],
    "col hidden": ['set hidden of entire column of range "C1" of active sheet to true'],
    "col width zero": [_set("C:C", "column width of X to 0")],
    "row height": [_set("3:3", "row height of X to 30")],
    "row hidden": ['set hidden of entire row of range "A4" of active sheet to true'],
    "row height zero": [_set("4:4", "row height of X to 0")],
    "row fit": [_set("B3", "font size of font object of X to 24")],
    "merge": ['merge range "B2:C3" of active sheet'],
    "merge unmerge": ['merge range "B2:C3" of active sheet',
                      'unmerge range "B2:C3" of active sheet'],
}  # fmt: skip


def records(data: bytes) -> list[list[str]]:
    """(kind, index, xml) of a saved workbook's sheet layout, cells and style records."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    out = []
    for name in ("sheetFormatPr", "cols", "mergeCells"):
        m = re.search(rf"<{name}\b[^>]*?/>|<{name}\b.*?</{name}>", sheet, re.S)
        out.append([name, "", m[0] if m else "absent"])
    for m in re.finditer(r'<row r="(\d+)"[^>]*>', sheet):
        out.append(["row", m[1], m[0]])
    for ref in REFS:
        m = re.search(rf'<c r="{ref}"[^>]*?/>|<c r="{ref}"[^>]*?>.*?</c>', sheet, re.S)
        out.append(["cell", ref, m[0] if m else "absent"])
    out += [r for r in style_records(data) if r[0] != "cell"]
    return out


def mac() -> Path:
    """The Mac capture: ``tests/captures/layout_apply.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, statements) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_layout_in{k}.xlsx", CONTAINER / f"xlio_layout_out{k}.xlsx"
        src.write_bytes(BASE.read_bytes())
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
    head = [
        f"# suite: {SUITE} (capture/layout_apply.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: tests/files/excel/style_base.xlsx opened, "
        "each case's change applied through AppleScript (style_apply.applescript) and saved; "
        "the saved sheet's layout elements, rows, cells and styles.xml records",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
