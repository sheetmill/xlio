"""Where, inside the bands ``picture_marks`` left, Excel's Insert Picture dialog marks a picture.

    uv run python -m capture.picture_bands mac                      # captures/picture_bands.tsv
    uv run python -m capture.picture_bands write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.picture_bands read JOB_DIR RESULT_DIR  # windows/picture_bands.tsv

Images made here, of varied colors unless named ``solid`` (one color, so that a PNG is small): PNGs
with a ``pHYs`` chunk of a given number of pixels per metre, JPEGs (by macOS's ``sips`` at a given
quality) with a JFIF density, at several pixel sizes. The cases separate a picture's resolution
from the resolution at which it is shown (Excel for Mac's dialog sizes a picture in whole points,
rounded down) and the width from the height, and compare what Excel stores with what it was given
(high and low JPEG quality, a solid PNG). Each inserted at B2 of ``picture_add``'s base by the
dialog, as ``picture_routes`` inserts them (the Mac: ``picture_add.applescript``'s ui route;
Windows: Alt, N, P, O, D and the file's path by the job format's ``press_keys``, version 1 as
listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md).
Recorded as ``picture_add`` records (the drawing part whole: size and any ``cstate``; each media
part's size and SHA-256), with each media part's pixel size (``pixels`` rows).
"""

from __future__ import annotations

import datetime
import hashlib
import io
import re
import struct
import subprocess
import tempfile
import zipfile
import zlib
from pathlib import Path

from capture import apply_job, cli, picture_add, picture_dpi, picture_routes
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "picture_bands"
COLUMNS = ["case", "kind", "index", "xml"]
# case -> (kind, resolution, width, height, JPEG quality); a PNG's resolution in pixels per
# metre, a JPEG's in dpi (JFIF); kind "png", "solid" (a one-color PNG) or "jfif"
Image = tuple[str, int, int, int, int]
MAC: dict[str, Image] = {
    "png 213": ("png", 8386, 200, 100, 0),
    "png 216": ("png", 8504, 200, 100, 0),
    "png 218": ("png", 8583, 200, 100, 0),
    "png 40x20 205": ("png", 8071, 40, 20, 0),
    "png 40x20 206": ("png", 8110, 40, 20, 0),
    "png 600x302 219": ("png", 8622, 600, 302, 0),
    "png 600x300 220": ("png", 8661, 600, 300, 0),
    "png 200x101 218": ("png", 8583, 200, 101, 0),
    "png 205x100 218": ("png", 8583, 205, 100, 0),
    "jfif 225": ("jfif", 225, 200, 100, 80),
    "jfif 230": ("jfif", 230, 200, 100, 80),
    "jfif 235": ("jfif", 235, 200, 100, 80),
    "jfif q100 220": ("jfif", 220, 200, 100, 100),
    "jfif q5 280": ("jfif", 280, 200, 100, 5),
    "solid 300": ("solid", 11811, 200, 100, 0),
}
WINDOWS: dict[str, Image] = {
    "jfif 221": ("jfif", 221, 200, 100, 80),
    "jfif 222": ("jfif", 222, 200, 100, 80),
    "jfif 225": ("jfif", 225, 200, 100, 80),
    "jfif 228": ("jfif", 228, 200, 100, 80),
    "png 8670": ("png", 8670, 200, 100, 0),
    "png 8683": ("png", 8683, 200, 100, 0),
    "png 8701": ("png", 8701, 200, 100, 0),
    "jfif 40x20 221": ("jfif", 221, 40, 20, 80),
    "jfif q100 230": ("jfif", 230, 200, 100, 100),
    "jfif q5 280": ("jfif", 280, 200, 100, 5),
    "solid 300": ("solid", 11811, 200, 100, 0),
}


def _name(case: str) -> str:
    return case.replace(" ", "_") + (".jpg" if case.startswith("jfif") else ".png")


def _png(width: int, height: int, ppm: int, solid: bool) -> bytes:
    """A PNG of varied colors (or one), with a ``pHYs`` chunk of ``ppm`` pixels per metre."""

    def chunk(kind: bytes, data: bytes) -> bytes:
        crc = struct.pack(">I", zlib.crc32(kind + data))
        return struct.pack(">I", len(data)) + kind + data + crc

    if solid:
        rows = (b"\x00" + bytes((40, 120, 200)) * width) * height
    else:
        rows = b"".join(
            b"\x00" + b"".join(bytes(((x * 7 + y * 3) % 256, (x * y) % 256, (x + 2 * y) % 256))
                               for x in range(width))
            for y in range(height)
        )  # fmt: skip
    head = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    phys = chunk(b"pHYs", struct.pack(">IIB", ppm, ppm, 1))
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", head) + phys
            + chunk(b"IDAT", zlib.compress(rows)) + chunk(b"IEND", b""))  # fmt: skip


def _jpeg(width: int, height: int, quality: int, tmp: Path) -> bytes:
    src, out = tmp / "in.png", tmp / "out.jpg"
    src.write_bytes(picture_routes._png(None, width, height))
    subprocess.run(["sips", "-s", "format", "jpeg", "-s", "formatOptions", str(quality),
                    str(src), "--out", str(out)],
                   capture_output=True, check=True, timeout=60)  # fmt: skip
    return out.read_bytes()


def images(folder: Path, cases: dict[str, Image]) -> dict[str, Path]:
    """Each case's image, under its file name."""
    made = {}
    with tempfile.TemporaryDirectory() as tmp:
        for case, (kind, resolution, width, height, quality) in cases.items():
            if kind == "jfif":
                data = picture_dpi.jpeg(_jpeg(width, height, quality, Path(tmp)), resolution, None)
            else:
                data = _png(width, height, resolution, kind == "solid")
            made[case] = folder / _name(case)
            made[case].write_bytes(data)
    return made


def _pixels(part: bytes) -> str:
    """A PNG's or JPEG's pixel size, ``WxH``."""
    if part[:8] == b"\x89PNG\r\n\x1a\n":
        width, height = struct.unpack(">II", part[16:24])
        return f"{width}x{height}"
    at = 2
    while at + 4 <= len(part):
        marker, length = part[at + 1], struct.unpack(">H", part[at + 2 : at + 4])[0]
        if marker in (0xC0, 0xC1, 0xC2):
            height, width = struct.unpack(">HH", part[at + 5 : at + 9])
            return f"{width}x{height}"
        at += 2 + length
    return "unknown"


def records(data: bytes) -> list[list[str]]:
    """``picture_add.records``, and each media part's pixel size."""
    out = picture_add.records(data)
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        for name in sorted(n for n in z.namelist() if n.startswith("xl/media/")):
            out.append(["pixels", name, _pixels(z.read(name))])
    return out


def _step(case: str) -> dict[str, object]:
    step = picture_routes._step("dialog png 96")
    keys = [{"input_path": _name(case)} if isinstance(k, dict) and "input_path" in k else k
            for k in step["keys"]]  # type: ignore[attr-defined]  # fmt: skip
    return {**step, "keys": keys}


def windows_write(
    job_id: str, out: Path, suite: str = SUITE, cases: dict[str, Image] = WINDOWS
) -> Path:
    """The Windows job's folder."""
    purpose = (f"{suite}: open a workbook, insert a picture of a given resolution by the "
               "Insert Picture dialog (keystrokes) and save an .xlsx copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    base = out / f"{suite}_base.xlsx"
    picture_add._base(base)
    folder = apply_job.write(job_id, out, purpose, {c: [_step(c)] for c in cases}, base)
    images(folder / "files", cases)
    return folder


def windows_read(
    job: Path, result: Path, suite: str = SUITE, cases: dict[str, Image] = WINDOWS
) -> Path:
    """``tests/captures/windows/<suite>.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of a base (built by",
              "  capture/picture_add.py) per case, inserts a picture made by",
              f"  capture/{suite}.py by the Insert Picture dialog (keystrokes) and saves",
              "  an .xlsx copy"]  # fmt: skip
    return apply_job.read(suite, f"capture/{suite}.py", method, job, result,
                          {c: [_step(c)] for c in cases}, records)  # fmt: skip


def mac(suite: str = SUITE, cases: dict[str, Image] = MAC) -> Path:
    """The Mac capture: ``tests/captures/<suite>.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    made = images(CONTAINER, cases)
    lines = []
    for name, path in made.items():
        data = path.read_bytes()
        lines.append(f"inputs\tmedia\t{name}\t{len(data)} {hashlib.sha256(data).hexdigest()}")
    try:
        for k, (case, path) in enumerate(made.items()):
            src, out = CONTAINER / f"xlio_band_in{k}.xlsx", CONTAINER / f"xlio_band_out{k}.xlsx"
            picture_add._base(src)
            out.unlink(missing_ok=True)
            try:
                run = subprocess.run(
                    ["osascript", str(HERE / "picture_add.applescript"), str(src), str(out), "ui",
                     "B2", str(path)],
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
        f"# suite: {suite} (capture/{suite}.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: images made by capture/{suite}.py "
        "(and sips), each inserted by the Insert Picture dialog (System Events, "
        "picture_add.applescript) into picture_add's base, and the workbook saved",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{suite}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
