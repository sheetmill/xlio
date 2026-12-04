"""How Excel writes a worksheet's ``<dimension>`` and the rows it adds, after cells change.

    uv run python -m capture.sheet_extent bases JOB_ID OUT_DIR     # the bases' job, for Windows
    uv run python -m capture.sheet_extent keep JOB_DIR RESULT_DIR  # files/excel/extent_*.xlsx
    uv run python -m capture.sheet_extent write JOB_ID OUT_DIR     # the cases' job, for Windows
    uv run python -m capture.sheet_extent read JOB_DIR RESULT_DIR  # .../windows/sheet_extent.tsv

Three bases, each with numbers in B2:D4 and a default font of its own (:data:`FONTS`: Calibri 11,
Aptos Narrow 11 and 12), are built with XlsxWriter and saved once by Excel for Windows (the
``bases`` job); ``keep`` stores those saves as ``tests/files/excel/extent_<font>.xlsx``. The cases
(:data:`CASES`) then open a copy of a saved base, change cells through the job format (``write``
with values, ``null`` clearing a cell; ``format``; ``set_size``) and save an ``.xlsx`` copy.
Recorded per case: the worksheet's root tag, its ``<dimension>``, its ``<sheetFormatPr>``, and
each row's start tag with its cells' references and ``s``.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture.fixtures import OUTPUT, strip

SUITE = "sheet_extent"
FONTS = {"calibri11": ("Calibri", 11), "aptos11": ("Aptos Narrow", 11),
         "aptos12": ("Aptos Narrow", 12)}  # fmt: skip


def base_path(font: str) -> Path:
    return OUTPUT / f"extent_{font}.xlsx"


def build(path: Path, name: str, size: int) -> None:
    """A workbook whose default font is ``name`` at ``size``, numbers in B2:D4 of Sheet1."""
    import xlsxwriter

    wb = xlsxwriter.Workbook(
        str(path), {"default_format_properties": {"font_name": name, "font_size": size}}
    )
    ws = wb.add_worksheet("Sheet1")
    for r in range(1, 4):
        for c in range(1, 4):
            ws.write_number(r, c, r * 10 + c)
    wb.close()


def _write(cells: str, values: list[list[object]]) -> dict[str, object]:
    return {"op": "write", "range": cells, "values": values}


ADD_PAST = [_write("F7", [[1]])]
CASES: dict[str, list[dict[str, object]]] = {
    **{f"{font} base": [] for font in FONTS},
    **{f"{font} add past": ADD_PAST for font in FONTS},
    "add above left": [_write("A1", [[1]])],
    "add inside": [_write("C3", [[5]])],
    "add in a row": [_write("F3", [[1]])],
    "add two rows": [_write("F7", [[1]]), _write("B9", [["text"]])],
    "clear last column": [_write("D2:D4", [[None], [None], [None]])],
    "clear last row": [_write("B4:D4", [[None, None, None]])],
    "clear all": [_write("B2:D4", [[None] * 3] * 3)],
    "clear and add": [_write("B2:D4", [[None] * 3] * 3), _write("F7", [[1]])],
    "format past": [{"op": "format", "range": "F9", "font": {"bold": True}}],
    "height past": [{"op": "set_size", "rows": "12:12", "height": 30}],
}
"""The cases; each opens the Calibri 11 base but the add past cases, one per font."""


def _base_of(case: str) -> Path:
    font = case.split(" ", 1)[0]
    return base_path(font if font in FONTS else "calibri11")


def records(data: bytes) -> list[list[str]]:
    """(kind, index, xml) of the first worksheet's root, dimension, format and rows."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    root = re.search(r"<worksheet\b[^>]*>", sheet)
    dim = re.search(r"<dimension\b[^>]*/>", sheet)
    fmt = re.search(r"<sheetFormatPr\b[^>]*/?>", sheet)
    out = [["root", "", root[0] if root else "absent"],
           ["dimension", "", dim[0] if dim else "absent"],
           ["sheetFormatPr", "", fmt[0] if fmt else "absent"]]  # fmt: skip
    for row in re.finditer(r"(<row\b[^>]*?)(/>|>(.*?)</row>)", sheet, re.S):
        tag = row[1] + (row[2] if row[2] == "/>" else ">")
        cells = re.findall(r'<c r="([A-Z]+\d+)"(?:[^>]*?\bs="(\d+)")?', row[3] or "")
        out.append(["row", tag, " ".join(f"{r}:{s}" if s else r for r, s in cells)])
    return out


def bases_write(job_id: str, out: Path) -> Path:
    """The bases' job: each base built, opened and saved as ``.xlsx``."""
    built = out / f"{job_id}-built"
    built.mkdir(parents=True)
    paths = {}
    for font, (name, size) in FONTS.items():
        paths[font] = built / f"{font}.xlsx"
        build(paths[font], name, size)
    purpose = "sheet_extent: open workbooks with a default font each and save .xlsx copies"
    return apply_job.write(job_id, out, purpose, {font: [] for font in FONTS}, paths)


def keep(job: Path, result: Path) -> list[Path]:
    """The bases' saves, stripped, as ``tests/files/excel/extent_<font>.xlsx``."""
    del job
    kept = []
    for k, font in enumerate(FONTS):
        data = (result / "artifacts" / f"case{k:02d}.saved.xlsx").read_bytes()
        base_path(font).write_bytes(strip(data))
        kept.append(base_path(font))
    return kept


def windows_write(job_id: str, out: Path) -> Path:
    """The cases' job."""
    purpose = ("sheet_extent: open a workbook Excel saved, add, clear or format cells, or set a "
               "row's height, and save an .xlsx copy")  # fmt: skip
    return apply_job.write(job_id, out, purpose, CASES, {c: _base_of(c) for c in CASES})


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/sheet_extent.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of",
              "  tests/files/excel/extent_<font>.xlsx per case through the object model, writes,",
              "  clears or formats cells (write, format) or sets a row's height (set_size) and",
              "  saves an .xlsx copy; recorded: the first worksheet's root tag, dimension,",
              "  sheetFormatPr, and each row's start tag with its cells (reference, and :s for a",
              "  cell format)"]  # fmt: skip
    return apply_job.read(SUITE, "capture/sheet_extent.py", method, job, result, CASES, records)


if __name__ == "__main__":
    cli.main(__doc__, {
        "bases": (bases_write, ["job_id", "out:path"], "write the bases' job folder"),
        "keep": (keep, ["job:path", "result:path"], "keep the bases Excel saved"),
        "write": (windows_write, ["job_id", "out:path"], "write the cases' job folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the cases' job result"),
    })  # fmt: skip
