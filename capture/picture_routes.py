"""Pictures by both of Excel's routes on both platforms: size, mark, and the bytes Excel stores.

    uv run python -m capture.picture_routes mac                      # captures/picture_routes.tsv
    uv run python -m capture.picture_routes write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.picture_routes read JOB_DIR RESULT_DIR  # windows/picture_routes.tsv

Images made here, 200 x 100 px of varied colors (so that re-encoding shows): a PNG with a
``pHYs`` chunk, a JPEG with a JFIF density, a JPEG with an EXIF resolution alone and a TIFF (its
own resolution tags; JPEG and TIFF from the PNG by macOS's ``sips``), each at 96, 219, 220 and 300
dpi; ``picture_types``' EMF and WMF. Each inserted at B2 of ``picture_add``'s base by both
routes: the Insert Picture dialog, as a person does (the Mac: ``picture_add.applescript``'s ui
route by System Events; Windows: Alt, N, P, O, D and the file's path by the job format's
``press_keys``), and the object model (the Mac: AppleScript's ``make new picture``; Windows: the
job format's ``add_picture``, ``Shapes.AddPicture2``), version 1 as listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md.
Recorded per case: the input's size and SHA-256, and what ``picture_types`` records (the drawing
part whole: anchor, size, ``a:blip`` and any ``cstate``; each media part's size and SHA-256).
"""

from __future__ import annotations

import datetime
import hashlib
import math
import re
import struct
import subprocess
import tempfile
import zlib
from pathlib import Path

from capture import apply_job, cli, picture_add, picture_dpi, picture_types, picture_win
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "picture_routes"
COLUMNS = ["case", "kind", "index", "xml"]
DPIS = (96, 219, 220, 300)
KINDS = ("png", "jfif", "exif", "tiff")
EXT = {"png": "png", "jfif": "jpg", "exif": "jpg", "tiff": "tiff"}
IMAGES = {f"{k} {d}": f"{k}{d}.{EXT[k]}" for k in KINDS for d in DPIS}
IMAGES |= {"emf": "pic.emf", "wmf": "pic.wmf"}
ROUTES = ("dialog", "script")
CASES = [f"{route} {image}" for route in ROUTES for image in IMAGES]


def _png(dpi: int | None, width: int = 200, height: int = 100) -> bytes:
    """A PNG of varied colors, with a ``pHYs`` chunk of ``dpi`` (pixels per metre) if given."""

    def chunk(kind: bytes, data: bytes) -> bytes:
        crc = struct.pack(">I", zlib.crc32(kind + data))
        return struct.pack(">I", len(data)) + kind + data + crc

    rows = b"".join(
        b"\x00" + b"".join(bytes(((x * 7 + y * 3) % 256, (x * y) % 256, (x + 2 * y) % 256))
                           for x in range(width))
        for y in range(height)
    )  # fmt: skip
    head = struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0)
    phys = b""
    if dpi is not None:  # rounded up: at least ``dpi``
        ppm = math.ceil(dpi / 0.0254)
        phys = chunk(b"pHYs", struct.pack(">IIB", ppm, ppm, 1))
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", head) + phys
            + chunk(b"IDAT", zlib.compress(rows)) + chunk(b"IEND", b""))  # fmt: skip


def _sips(src: Path, kind: str, out: Path, dpi: int) -> bytes:
    subprocess.run(["sips", "-s", "format", kind, "-s", "dpiWidth", str(dpi), "-s", "dpiHeight",
                    str(dpi), str(src), "--out", str(out)],
                   capture_output=True, check=True, timeout=60)  # fmt: skip
    return out.read_bytes()


def images(folder: Path) -> dict[str, Path]:
    """Each image, under its file name."""
    made: dict[str, Path] = {}
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / "in.png"
        src.write_bytes(_png(None))
        jpeg = _sips(src, "jpeg", Path(tmp) / "out.jpg", 72)
        for d in DPIS:
            data = {"png": _png(d), "jfif": picture_dpi.jpeg(jpeg, d, None),
                    "exif": picture_dpi.jpeg(jpeg, None, d),
                    "tiff": _sips(src, "tiff", Path(tmp) / f"out{d}.tiff", d)}  # fmt: skip
            for kind in KINDS:
                name = f"{kind} {d}"
                made[name] = folder / IMAGES[name]
                made[name].write_bytes(data[kind])
    made["emf"] = folder / IMAGES["emf"]
    made["emf"].write_bytes(picture_dpi.emf())
    made["wmf"] = folder / IMAGES["wmf"]
    made["wmf"].write_bytes(picture_types.wmf())
    return made


def _step(case: str) -> dict[str, object]:
    route, _, image = case.partition(" ")
    if route == "script":
        return {"op": "add_picture", "file": IMAGES[image], "range": "Data!B2"}
    step = picture_win._ui("png")
    keys = [{"input_path": IMAGES[image]} if isinstance(k, dict) and "input_path" in k else k
            for k in step["keys"]]  # type: ignore[attr-defined]  # fmt: skip
    return {**step, "keys": keys}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("picture_routes: open a workbook, insert a picture by the Insert Picture dialog "
               "(keystrokes) or Shapes.AddPicture2, and save an .xlsx copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    base = out / "picture_routes_base.xlsx"
    picture_add._base(base)
    folder = apply_job.write(job_id, out, purpose, {c: [_step(c)] for c in CASES}, base)
    images(folder / "files")
    return folder


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/picture_routes.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of a base (built by",
              "  capture/picture_add.py) per case, inserts a picture made by",
              "  capture/picture_routes.py by the Insert Picture dialog (keystrokes) or",
              "  Shapes.AddPicture2, and saves an .xlsx copy"]  # fmt: skip
    return apply_job.read(SUITE, "capture/picture_routes.py", method, job, result,
                          {c: [_step(c)] for c in CASES}, picture_types.records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/picture_routes.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    made = images(CONTAINER)
    lines = []
    for name, path in made.items():
        data = path.read_bytes()
        lines.append(f"inputs\tmedia\t{name}\t{len(data)} {hashlib.sha256(data).hexdigest()}")
    try:
        for k, case in enumerate(CASES):
            route, _, image = case.partition(" ")
            src, out = CONTAINER / f"xlio_route_in{k}.xlsx", CONTAINER / f"xlio_route_out{k}.xlsx"
            picture_add._base(src)
            out.unlink(missing_ok=True)
            try:
                run = subprocess.run(
                    ["osascript", str(HERE / "picture_add.applescript"), str(src), str(out),
                     "ui" if route == "dialog" else "script", "B2", str(made[image])],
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
        f"# suite: {SUITE} (capture/picture_routes.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: images made by capture/picture_routes.py "
        "(and sips), each inserted by the Insert Picture dialog (System Events) or make new "
        "picture (picture_add.applescript) into picture_add's base, and the workbook saved",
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
