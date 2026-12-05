"""What Excel for Mac writes for a picture it inserts, by a person's route and by scripting.

    uv run python -m capture.picture_add mac     # tests/captures/picture_add.tsv

Images made here (PNG 40 x 20 px, GIF 30 x 10, BMP 20 x 10, each one color) and by macOS's ``sips``
from the PNG (JPEG, TIFF), saved in Excel's container. A plain base (sheet ``Data``, XlsxWriter).
Routes (``picture_add.applescript``): ``ui``, as a person inserts one (Insert > Picture > Place over
Cells > Picture from File..., by System Events); ``script``, Excel's AppleScript ``make new
picture`` (embedded, at the cell's corner), Excel for Mac's counterpart of ``Shapes.AddPicture``, at
the size Excel gives it (Excel refuses to scale it to its own size, -50).
Cases: each route with the PNG at B2; the script route with the PNG twice at B2 and at D5; and with
each other type. Recorded per case: the sheet's ``<drawing>``, the drawing part whole, its
relationships, the content types, and each media part's name, size and SHA-256.
"""

from __future__ import annotations

import datetime
import hashlib
import io
import re
import struct
import subprocess
import zipfile
import zlib
from pathlib import Path

from capture import cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "picture_add"
COLUMNS = ["case", "kind", "index", "xml"]


def png(width: int = 40, height: int = 20) -> bytes:
    """A one-color PNG, without a resolution of its own."""

    def chunk(kind: bytes, data: bytes) -> bytes:
        return (
            struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))
        )

    rows = b"".join(b"\x00" + b"\x30\x80\xc0" * width for _ in range(height))
    head = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", head) + chunk(b"IDAT", zlib.compress(rows))
            + chunk(b"IEND", b""))  # fmt: skip


def gif(width: int = 30, height: int = 10) -> bytes:
    """A one-color GIF: a two-entry palette, every pixel index 0, LZW with 2-bit codes."""
    head = b"GIF89a" + struct.pack("<HHBBB", width, height, 0x80, 0, 0) + b"\x30\x80\xc0\0\0\0"
    image = b"\x2c" + struct.pack("<HHHHB", 0, 0, width, height, 0)
    stream: list[int] = []
    for k in range(width * height):  # a clear code every two pixels keeps codes at 3 bits
        if k % 2 == 0:
            stream.append(4)
        stream.append(0)
    stream.append(5)
    out, bits, nbits = bytearray(), 0, 0
    for code in stream:
        bits |= code << nbits
        nbits += 3
        while nbits >= 8:
            out.append(bits & 0xFF)
            bits >>= 8
            nbits -= 8
    if nbits:
        out.append(bits & 0xFF)
    blocks = b"".join(bytes([len(out[i : i + 255])]) + out[i : i + 255]
                      for i in range(0, len(out), 255))  # fmt: skip
    return head + image + b"\x02" + blocks + b"\x00\x3b"


def bmp(width: int = 20, height: int = 10) -> bytes:
    """A one-color 24-bit BMP."""
    row = b"\xc0\x80\x30" * width
    row += b"\0" * (-len(row) % 4)
    pixels = row * height
    info = struct.pack("<IiiHHIIiiII", 40, width, height, 1, 24, 0, len(pixels), 2835, 2835, 0, 0)
    return b"BM" + struct.pack("<IHHI", 14 + 40 + len(pixels), 0, 0, 54) + info + pixels


def _base(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    wb.add_worksheet("Data").write_string(0, 0, "pictures")
    wb.close()


# case -> (route, cell, images)
CASES: dict[str, tuple[str, str, list[str]]] = {
    "ui png": ("ui", "B2", ["png"]),
    "script png": ("script", "B2", ["png"]),
    "script png twice": ("script", "B2", ["png", "png"]),
    "script png at D5": ("script", "D5", ["png"]),
    "script gif": ("script", "B2", ["gif"]),
    "script bmp": ("script", "B2", ["bmp"]),
    "script jpeg": ("script", "B2", ["jpeg"]),
    "script tiff": ("script", "B2", ["tiff"]),
}


def images(folder: Path) -> dict[str, Path]:
    made = {"png": folder / "xlio_pic.png", "gif": folder / "xlio_pic.gif",
            "bmp": folder / "xlio_pic.bmp"}  # fmt: skip
    made["png"].write_bytes(png())
    made["gif"].write_bytes(gif())
    made["bmp"].write_bytes(bmp())
    for kind, ext in (("jpeg", "jpg"), ("tiff", "tiff")):
        made[kind] = folder / f"xlio_pic.{ext}"
        subprocess.run(["sips", "-s", "format", kind, str(made["png"]), "--out", str(made[kind])],
                       capture_output=True, check=True, timeout=60)  # fmt: skip
    return made


def records(data: bytes) -> list[list[str]]:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = z.namelist()
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        m = re.search(r"<drawing\b[^>]*/>", sheet)
        out = [["sheet", "drawing", m[0] if m else "absent"]]
        for name in sorted(n for n in names if n.startswith("xl/drawings/")):
            out.append(["part", name, _one_line(z.read(name).decode("utf-8", "replace"))])
        rels = "xl/worksheets/_rels/sheet1.xml.rels"
        out.append(["rels", rels, _one_line(z.read(rels).decode()) if rels in names else "absent"])
        out.append(["types", "", _one_line(z.read("[Content_Types].xml").decode())])
        for name in sorted(n for n in names if n.startswith("xl/media/")):
            data_ = z.read(name)
            out.append(["media", name, f"{len(data_)} {hashlib.sha256(data_).hexdigest()}"])
    return out


def mac() -> Path:
    """The Mac capture: ``tests/captures/picture_add.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    made = images(CONTAINER)
    lines = []
    for kind, path in made.items():
        data = path.read_bytes()
        lines.append(f"inputs\tmedia\t{kind}\t{len(data)} {hashlib.sha256(data).hexdigest()}")
    try:
        for k, (case, (route, cell, kinds)) in enumerate(CASES.items()):
            src, out = CONTAINER / f"xlio_pic_in{k}.xlsx", CONTAINER / f"xlio_pic_out{k}.xlsx"
            _base(src)
            out.unlink(missing_ok=True)
            try:
                run = subprocess.run(
                    ["osascript", str(HERE / "picture_add.applescript"), str(src), str(out), route,
                     cell, *(str(made[t]) for t in kinds)],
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
        f"# suite: {SUITE} (capture/picture_add.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: images made by capture/picture_add.py (and "
        "sips), inserted by picture_add.applescript (System Events for the ui route, make new "
        "picture for the script route) into a base XlsxWriter builds, and the workbook saved",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
