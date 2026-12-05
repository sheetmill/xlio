"""What Excel for Mac stores for an SVG, EMF, WMF or WebP picture it inserts.

    uv run python -m capture.picture_types mac     # tests/captures/picture_types.tsv

The routes of ``capture/picture_add.py`` (``picture_add.applescript``: the Insert > Picture dialog
by System Events, and AppleScript's ``make new picture``) with images made here, 40 x 20 one color:
an SVG (text), an EMF and a WMF (a rectangle each, written record by record), and a lossless WebP
(made by ``cwebp`` from ``picture_add``'s PNG, kept here as bytes). Cases: each type by the
script route; SVG and WebP by the dialog too. Recorded per case as ``picture_add`` records (the
drawing part whole shows an SVG's ``asvg:svgBlip`` and fallback), each SVG part's text whole and
each PNG part's size in pixels and bytes (base64), and each input's size and hash.
"""

from __future__ import annotations

import base64
import datetime
import hashlib
import io
import re
import struct
import subprocess
import zipfile
from pathlib import Path

from capture import cli, picture_add
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "picture_types"
WEBP = base64.b64decode("UklGRh4AAABXRUJQVlA4TBEAAAAvJ8AEAAdQwMIUuP+BiOh/AAA=")
SVG = (b'<svg xmlns="http://www.w3.org/2000/svg" width="40" height="20" viewBox="0 0 40 20">'
       b'<rect width="40" height="20" fill="#3080c0"/></svg>')  # fmt: skip


def emf() -> bytes:
    """An EMF of one rectangle, 40 x 20 device units: header, rectangle, end."""
    rect = struct.pack("<II4i", 43, 24, 0, 0, 39, 19)  # EMR_RECTANGLE
    eof = struct.pack("<IIIII", 14, 20, 0, 16, 20)  # EMR_EOF
    size = 88 + len(rect) + len(eof)
    header = struct.pack(
        "<II4i4iIIIIHHIII2i2i", 1, 88, 0, 0, 39, 19, 0, 0, 1058, 529, 0x464D4520, 0x10000,
        size, 3, 1, 0, 0, 0, 0, 1024, 768, 270, 203,
    )  # fmt: skip
    return header + rect + eof


def wmf() -> bytes:
    """A placeable WMF of one rectangle, 40 x 20 at 96 units an inch."""
    records = struct.pack("<IHhh", 5, 0x020B, 0, 0)  # SetWindowOrg(0, 0)
    records += struct.pack("<IHhh", 5, 0x020C, 20, 40)  # SetWindowExt(20, 40)
    records += struct.pack("<IHhhhh", 7, 0x041B, 20, 40, 0, 0)  # Rectangle(0, 0, 40, 20)
    records += struct.pack("<IH", 3, 0)  # EOF
    words = 9 + len(records) // 2
    meta = struct.pack("<HHHIHIH", 1, 9, 0x0300, words, 0, 7, 0)
    head = struct.pack("<IHhhhhHI", 0x9AC6CDD7, 0, 0, 0, 40, 20, 96, 0)
    check = 0
    for (word,) in struct.iter_unpack("<H", head[:20]):
        check ^= word
    return head + struct.pack("<H", check) + meta + records


# case -> (route, images)
CASES: dict[str, tuple[str, list[str]]] = {
    "script svg": ("script", ["svg"]),
    "ui svg": ("ui", ["svg"]),
    "script emf": ("script", ["emf"]),
    "script wmf": ("script", ["wmf"]),
    "script webp": ("script", ["webp"]),
    "ui webp": ("ui", ["webp"]),
}


def images(folder: Path) -> dict[str, Path]:
    made = {kind: folder / f"xlio_pic.{kind}" for kind in ("svg", "emf", "wmf", "webp")}
    made["svg"].write_bytes(SVG)
    made["emf"].write_bytes(emf())
    made["wmf"].write_bytes(wmf())
    made["webp"].write_bytes(WEBP)
    return made


def records(data: bytes) -> list[list[str]]:
    """``picture_add.records``; each SVG part's text whole and each PNG's size and bytes."""
    out = picture_add.records(data)
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        for name in sorted(n for n in z.namelist() if n.startswith("xl/media/")):
            part = z.read(name)
            if name.endswith(".svg"):
                out.append(["svg", name, _one_line(part.decode("utf-8", "replace"))])
            elif name.endswith(".png"):
                width, height = struct.unpack(">II", part[16:24])
                out.append(["png", name, f"{width}x{height} {base64.b64encode(part).decode()}"])
    return out


def mac() -> Path:
    """The Mac capture: ``tests/captures/picture_types.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    made = images(CONTAINER)
    lines = []
    for kind, path in made.items():
        data = path.read_bytes()
        lines.append(f"inputs\tmedia\t{kind}\t{len(data)} {hashlib.sha256(data).hexdigest()}")
    try:
        for k, (case, (route, kinds)) in enumerate(CASES.items()):
            src, out = CONTAINER / f"xlio_pt_in{k}.xlsx", CONTAINER / f"xlio_pt_out{k}.xlsx"
            picture_add._base(src)
            out.unlink(missing_ok=True)
            try:
                run = subprocess.run(
                    ["osascript", str(HERE / "picture_add.applescript"), str(src), str(out), route,
                     "B2", *(str(made[t]) for t in kinds)],
                    capture_output=True, text=True, check=False, timeout=int(TIME_LIMIT),
                )  # fmt: skip
                if run.returncode != 0 or not out.exists():
                    said = re.search(r"error: (.*)", run.stderr)
                    error = _one_line(said[1] if said else run.stderr)[:300]
                    lines.append("\t".join([case, "refused", "", error]))
                else:
                    lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
            finally:
                src.unlink(missing_ok=True)
                out.unlink(missing_ok=True)
            print(case, flush=True)
    finally:
        for path in made.values():
            path.unlink(missing_ok=True)
    head = [
        f"# suite: {SUITE} (capture/picture_types.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: images made by capture/picture_types.py, "
        "inserted by picture_add.applescript (System Events for the ui route, make new picture "
        "for the script route) into a base XlsxWriter builds, and the workbook saved",
        "\t".join(picture_add.COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
