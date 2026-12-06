"""What Excel for Windows writes for a picture it inserts, by its dialog and by its object model.

    uv run python -m capture.picture_win write JOB_ID OUT_DIR     # the job folder
    uv run python -m capture.picture_win read JOB_DIR RESULT_DIR  # .../windows/picture_add.tsv

The Windows twin of ``capture/picture_add.py`` and ``capture/picture_types.py``, by the job
format's ``add_picture`` (``Shapes.AddPicture2``, embedded, at the picture's own size) and
``press_keys`` with ``input_path`` (Insert > Pictures > Place over Cells > This Device: Alt, N, P,
O, D, the file's path typed, Enter), version 1 as listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md.
The images are theirs (PNG, GIF, BMP, SVG, EMF, WMF and WebP made in Python; JPEG and TIFF by
macOS's ``sips`` from the PNG). Cases beyond the Mac's: a picture beside a text box the base
holds (ids beside another drawing object), the same PNG on two sheets (one media part or two).
Recorded per case: what ``picture_types`` records for every drawing part, each sheet's
``<drawing>``, and every part of the saved copy that holds a file path (``paths``).
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, picture_add, picture_types

SUITE = "picture_add"
FILES = {"png": "pic.png", "gif": "pic.gif", "bmp": "pic.bmp", "jpeg": "pic.jpg",
         "tiff": "pic.tiff", "svg": "pic.svg", "emf": "pic.emf", "wmf": "pic.wmf",
         "webp": "pic.webp"}  # fmt: skip


def _script(kind: str, cell: str = "B2", sheet: str = "Data") -> dict[str, object]:
    return {"op": "add_picture", "file": FILES[kind], "range": f"{sheet}!{cell}"}


def _ui(kind: str) -> dict[str, object]:
    keys: list[object] = [{"key": "alt"}, {"wait": 1}, "n", {"wait": 1}, "p", {"wait": 1}, "o",
                          {"wait": 1}, "d", {"wait": 3}, {"input_path": FILES[kind]}, {"wait": 1},
                          {"key": "enter"}, {"wait": 4}]  # fmt: skip
    return {"op": "press_keys", "sheet": "Data", "select": "Data!B2", "keys": keys}


# case -> (base, steps)
CASES: dict[str, tuple[str, list[dict[str, object]]]] = {
    "ui png": ("plain", [_ui("png")]),
    "script png": ("plain", [_script("png")]),
    "script png twice": ("plain", [_script("png"), _script("png")]),
    "script png at D5": ("plain", [_script("png", "D5")]),
    "script gif": ("plain", [_script("gif")]),
    "script bmp": ("plain", [_script("bmp")]),
    "script jpeg": ("plain", [_script("jpeg")]),
    "script tiff": ("plain", [_script("tiff")]),
    "script svg": ("plain", [_script("svg")]),
    "ui svg": ("plain", [_ui("svg")]),
    "script emf": ("plain", [_script("emf")]),
    "script wmf": ("plain", [_script("wmf")]),
    "script webp": ("plain", [_script("webp")]),
    "beside a text box": ("textbox", [_script("png", "D5")]),
    "two sheets": ("two", [_script("png"), _script("png", "B2", "Other")]),
}


def _textbox(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    ws.write_string(0, 0, "pictures")
    ws.insert_textbox("B2", "a text box")
    wb.close()


def _two(path: Path) -> None:
    import xlsxwriter

    wb = xlsxwriter.Workbook(str(path))
    for name in ("Data", "Other"):
        wb.add_worksheet(name).write_string(0, 0, "pictures")
    wb.close()


BASES = {"plain": picture_add._base, "textbox": _textbox, "two": _two}


def images(folder: Path) -> None:
    """The input pictures, under the names the steps give."""
    made = picture_add.images(folder) | picture_types.images(folder)
    for kind, name in FILES.items():
        (folder / name).write_bytes(made[kind].read_bytes())
    for path in made.values():
        path.unlink()


def records(data: bytes) -> list[list[str]]:
    """``picture_types.records``, the second sheet's ``<drawing>``, and parts naming a path."""
    out = picture_types.records(data)
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = z.namelist()
        if "xl/worksheets/sheet2.xml" in names:
            m = re.search(r"<drawing\b[^>]*/>", z.read("xl/worksheets/sheet2.xml").decode())
            out.append(["sheet2", "drawing", m[0] if m else "absent"])
        found = []
        for name in names:
            if name.startswith("xl/media/"):
                continue
            text = z.read(name).decode("utf-8", "replace")
            if re.search(r"[A-Za-z]:\\\\|\\\\Users\\\\|/Users/|file:///", text):
                found.append(name)
        out.append(["paths", "", " ".join(found) or "none"])
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("picture_add: open a workbook, insert pictures by the dialog (keystrokes) or "
               "Shapes.AddPicture2 and save an .xlsx copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    built = {}
    for kind, make in BASES.items():
        built[kind] = out / f"picture_{kind}.xlsx"
        make(built[kind])
    steps = {case: s for case, (_, s) in CASES.items()}
    folder = apply_job.write(job_id, out, purpose, steps,
                             {case: built[b] for case, (b, _) in CASES.items()})  # fmt: skip
    images(folder / "files")
    return folder


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/picture_add.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of a base (built by",
              "  capture/picture_win.py) per case, inserts pictures made there by the dialog",
              "  (keystrokes) or Shapes.AddPicture2, and saves an .xlsx copy"]  # fmt: skip
    steps = {case: s for case, (_, s) in CASES.items()}
    return apply_job.read(SUITE, "capture/picture_win.py", method, job, result, steps, records)


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
