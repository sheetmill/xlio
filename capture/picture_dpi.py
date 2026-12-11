"""The size and compression mark Excel gives a picture by its resolution, and an EMF by its frame.

    uv run python -m capture.picture_dpi mac                      # captures/picture_dpi.tsv
    uv run python -m capture.picture_dpi write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.picture_dpi read JOB_DIR RESULT_DIR  # windows/picture_dpi.tsv

Images made here from ``picture_add``'s 40 x 20 px PNG (its JPEG by macOS's ``sips``), their
resolution written in: JPEGs with a JFIF density, an EXIF resolution (``XResolution``,
``YResolution``, inches), or both at different values; PNGs with a ``pHYs`` chunk; an EMF whose
frame (``rclFrame``) is twice its bounds' size. Each inserted at B2 of ``picture_add``'s base by
the Insert Picture dialog, as a person does (the Mac: ``picture_add.applescript``'s ui route;
Windows: ``picture_win``'s keystrokes, by the job format's ``press_keys``, version 1 as listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md).
Recorded as ``picture_types`` records: the drawing part whole (the picture's size, its ``a:blip``
with any ``cstate``) and each media part's size and SHA-256.
"""

from __future__ import annotations

import datetime
import hashlib
import re
import struct
import subprocess
import tempfile
import zlib
from pathlib import Path

from capture import apply_job, cli, picture_add, picture_types, picture_win
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "picture_dpi"
COLUMNS = ["case", "kind", "index", "xml"]
# case -> (file name, kind, JFIF dpi, EXIF dpi, PNG dpi)
CASES: dict[str, tuple[str, str, int | None, int | None, int | None]] = {
    "jpeg jfif 72 exif 300": ("j72e300.jpg", "jpeg", 72, 300, None),
    "jpeg exif 300": ("je300.jpg", "jpeg", None, 300, None),
    "jpeg jfif 300": ("j300.jpg", "jpeg", 300, None, None),
    "jpeg jfif 219": ("j219.jpg", "jpeg", 219, None, None),
    "jpeg jfif 220": ("j220.jpg", "jpeg", 220, None, None),
    "png 96": ("p96.png", "png", None, None, 96),
    "png 219": ("p219.png", "png", None, None, 219),
    "png 220": ("p220.png", "png", None, None, 220),
    "png 300": ("p300.png", "png", None, None, 300),
    "emf frame twice": ("frame.emf", "emf", None, None, None),
}


def _segments(jpeg: bytes) -> list[bytes]:
    """A JPEG's segments after SOI, up to and including SOS and the rest of the file."""
    out, at = [], 2
    while at < len(jpeg):
        marker = jpeg[at : at + 2]
        if marker == b"\xff\xda":
            out.append(jpeg[at:])
            break
        (length,) = struct.unpack(">H", jpeg[at + 2 : at + 4])
        out.append(jpeg[at : at + 2 + length])
        at += 2 + length
    return out


def jpeg(base: bytes, jfif: int | None, exif: int | None) -> bytes:
    """``base`` with its APP0 and APP1 segments replaced: a JFIF density, an EXIF resolution."""
    kept = [s for s in _segments(base) if s[:2] not in (b"\xff\xe0", b"\xff\xe1")]
    head = []
    if jfif is not None:
        body = b"JFIF\x00\x01\x01\x01" + struct.pack(">HHBB", jfif, jfif, 0, 0)
        head.append(b"\xff\xe0" + struct.pack(">H", len(body) + 2) + body)
    if exif is not None:
        entries = [(0x011A, 5, 1, 50), (0x011B, 5, 1, 58), (0x0128, 3, 1, 2 << 16)]
        ifd = (
            struct.pack(">H", len(entries))
            + b"".join(
                struct.pack(">HHII", tag, kind, count, value) for tag, kind, count, value in entries
            )
            + struct.pack(">I", 0)
        )
        tiff = b"MM\x00*" + struct.pack(">I", 8) + ifd + struct.pack(">IIII", exif, 1, exif, 1)
        body = b"Exif\x00\x00" + tiff
        head.append(b"\xff\xe1" + struct.pack(">H", len(body) + 2) + body)
    return b"\xff\xd8" + b"".join(head) + b"".join(kept)


def png(dpi: int) -> bytes:
    """``picture_add``'s PNG with a ``pHYs`` chunk of ``dpi`` (pixels per metre, rounded)."""
    data = picture_add.png()
    ppm = round(dpi / 0.0254)
    body = struct.pack(">IIB", ppm, ppm, 1)
    chunk = struct.pack(">I", 9) + b"pHYs" + body + struct.pack(">I", zlib.crc32(b"pHYs" + body))
    at = data.index(b"IDAT") - 4
    return data[:at] + chunk + data[at:]


def emf() -> bytes:
    """``picture_types``' EMF with its frame twice its bounds' size (0.01 mm)."""
    data = bytearray(picture_types.emf())
    data[24:40] = struct.pack("<4i", 0, 0, 2117, 1058)
    return bytes(data)


def images(folder: Path) -> dict[str, Path]:
    """Each case's image, under its file name."""
    with tempfile.TemporaryDirectory() as tmp:
        src, out = Path(tmp) / "in.png", Path(tmp) / "out.jpg"
        src.write_bytes(picture_add.png())
        subprocess.run(["sips", "-s", "format", "jpeg", str(src), "--out", str(out)],
                       capture_output=True, check=True, timeout=60)  # fmt: skip
        base = out.read_bytes()
    made = {}
    for case, (name, kind, jfif, exif, dpi) in CASES.items():
        if kind == "jpeg":
            data = jpeg(base, jfif, exif)
        elif kind == "png":
            assert dpi is not None
            data = png(dpi)
        else:
            data = emf()
        made[case] = folder / name
        made[case].write_bytes(data)
    return made


def _step(case: str) -> dict[str, object]:
    step = picture_win._ui("png")
    keys = [{"input_path": CASES[case][0]} if isinstance(k, dict) and "input_path" in k else k
            for k in step["keys"]]  # type: ignore[attr-defined]  # fmt: skip
    return {**step, "keys": keys}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("picture_dpi: open a workbook, insert a picture of a given resolution by the "
               "Insert Picture dialog (keystrokes) and save an .xlsx copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    base = out / "picture_dpi_base.xlsx"
    picture_add._base(base)
    folder = apply_job.write(job_id, out, purpose, {c: [_step(c)] for c in CASES}, base)
    images(folder / "files")
    return folder


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/picture_dpi.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of a base (built by",
              "  capture/picture_add.py) per case, inserts a picture made by",
              "  capture/picture_dpi.py by the Insert Picture dialog (keystrokes) and saves an",
              "  .xlsx copy"]  # fmt: skip
    steps = {c: [_step(c)] for c in CASES}
    return apply_job.read(SUITE, "capture/picture_dpi.py", method, job, result, steps,
                          picture_types.records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/picture_dpi.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    made = images(CONTAINER)
    lines = []
    for case, path in made.items():
        data = path.read_bytes()
        lines.append(f"inputs\tmedia\t{case}\t{len(data)} {hashlib.sha256(data).hexdigest()}")
    try:
        for k, (case, path) in enumerate(made.items()):
            src, out = CONTAINER / f"xlio_dpi_in{k}.xlsx", CONTAINER / f"xlio_dpi_out{k}.xlsx"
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
                    lines += [
                        "\t".join([case, *r]) for r in picture_types.records(out.read_bytes())
                    ]
            finally:
                src.unlink(missing_ok=True)
                out.unlink(missing_ok=True)
            print(case, flush=True)
    finally:
        for path in made.values():
            path.unlink(missing_ok=True)
    head = [
        f"# suite: {SUITE} (capture/picture_dpi.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: images made by capture/picture_dpi.py "
        "(and sips), each inserted by the Insert Picture dialog (picture_add.applescript, ui "
        "route) into picture_add's base, and the workbook saved",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
