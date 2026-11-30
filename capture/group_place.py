"""Where Excel draws the pictures inside a group shape (``xdr:grpSp``), measured on screen.

    uv run python -m capture.group_place write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.group_place read JOB_DIR RESULT_DIR  # the Windows capture
    uv run python -m capture.group_place mac                      # the Mac twin
    uv run python -m capture.group_place measure PNG              # one screenshot, measured

One workbook per case (:data:`CASES`), each holding three solid-color pictures: a green
reference with the group's anchor kind beside it in the same rows (columns H to L, the size of
the group's anchor), and a group anchored at B3 whose children are a red picture filling the
group's child extent (``chOff``, ``chExt``) and a blue picture inside it. Each workbook is opened
at zoom 100, scrolled to A1 with the selection parked off view, and its window captured (Windows:
the job's ``capture_window``; Mac: ``screencapture`` of the main display).

Measured per case, from the largest connected region of each color (blue's taken only near
the red box, as other things on the screen may be blue): the group's box (red)
against its anchor's (green): ``group w`` and ``group h`` are its size over the reference's,
``group t`` its top's distance from the reference's top over the reference's height, and, for a
two-cell anchor, ``group l`` its left's distance from the anchor's left (the reference's left
less six default columns, a column being a quarter of the reference) over the anchor's width;
and the blue picture's box as fractions of the red one (``inner l``, ``inner t``, ``inner w``,
``inner h``). Empty where a color is not drawn. Pixel boxes are kept beside them.
"""

from __future__ import annotations

import datetime
import hashlib
import io
import json
import re
import struct
import subprocess
import sys
import zipfile
import zlib
from dataclasses import dataclass
from pathlib import Path

from capture import cli
from capture.csv_job import REQUIRES
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.fixtures import png
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, excel_version

SUITE = "group_place"
WINDOWS = CAPTURES / "windows"
DRAWING = "xl/drawings/drawing1.xml"
DRAWING_RELS = "xl/drawings/_rels/drawing1.xml.rels"
RED, GREEN, BLUE = (220, 30, 30), (30, 170, 60), (40, 60, 220)
COLUMNS = [
    "case", "outcome", "group l", "group t", "group w", "group h",
    "inner l", "inner t", "inner w", "inner h", "green px", "red px", "blue px",
]  # fmt: skip
XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

# The group's anchor: B3 to F13, four default columns by ten default rows. Its EMU size is
# Excel for Windows' default cell (64 px = 48 pt by 20 px = 15 pt), used where a file must
# state one (a group's a:xfrm, a one-cell or absolute anchor's ext).
OX, OY, W, H = 609_600, 381_000, 2_438_400, 1_905_000
Box = tuple[float, float, float, float]


@dataclass(frozen=True)
class Group:
    """A group: its ``a:xfrm`` (off, ext, chOff, chExt), attributes, and children."""

    off: tuple[int, int] = (OX, OY)
    ext: tuple[int, int] = (W, H)
    ch_off: tuple[int, int] = (OX, OY)
    ch_ext: tuple[int, int] = (W, H)
    attrs: str = ""
    children: tuple[tuple[str, Box | Nested, str], ...] = ()
    """(color, box as fractions of the child extent or a nested group, cNvPr attributes)."""

    def place(self, box: Box) -> tuple[int, int, int, int]:
        """A box given as fractions of the child extent, in child coordinates."""
        (cx, cy), (cw, ch) = self.ch_off, self.ch_ext
        scale_w = cw or W  # a zero extent: the children are written as if it were the anchor's
        scale_h = ch or H
        return (
            round(cx + box[0] * scale_w),
            round(cy + box[1] * scale_h),
            round(box[2] * scale_w),
            round(box[3] * scale_h),
        )


@dataclass(frozen=True)
class Nested(Group):
    """A group inside a group, at ``off_box`` (fractions of its parent's child extent)."""

    off_box: Box = (0.0, 0.0, 1.0, 1.0)


def _xfrm(off: tuple[int, int], ext: tuple[int, int], attrs: str = "", child: str = "") -> str:
    return (
        f'<a:xfrm{attrs}><a:off x="{off[0]}" y="{off[1]}"/>'
        f'<a:ext cx="{ext[0]}" cy="{ext[1]}"/>{child}</a:xfrm>'
    )


def _pic(n: int, color: str, frame: tuple[int, int, int, int], attrs: str = "") -> str:
    x, y, w, h = frame
    return (
        f'<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="{n}" name="{color} {n}"{attrs}/>'
        '<xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>'
        f'<xdr:blipFill><a:blip r:embed="{color}"/><a:stretch><a:fillRect/></a:stretch>'
        f"</xdr:blipFill><xdr:spPr>{_xfrm((x, y), (w, h))}"
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>'
    )


def _group(group: Group, frame: tuple[int, int, int, int] | None, ids: list[int]) -> str:
    """A group's element; ``frame`` places a nested group in its parent's child coordinates."""
    off, ext = (frame[:2], frame[2:]) if frame is not None else (group.off, group.ext)
    ids[0] += 1
    own = ids[0]
    child = (
        f'<a:chOff x="{group.ch_off[0]}" y="{group.ch_off[1]}"/>'
        f'<a:chExt cx="{group.ch_ext[0]}" cy="{group.ch_ext[1]}"/>'
    )
    body = []
    for color, box, attrs in group.children:
        if isinstance(box, Nested):
            body.append(_group(box, group.place(box.off_box), ids))
        else:
            ids[0] += 1
            body.append(_pic(ids[0], color, group.place(box), attrs))
    return (
        f'<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="{own}" name="Group {own}"/><xdr:cNvGrpSpPr/>'
        f"</xdr:nvGrpSpPr><xdr:grpSpPr>{_xfrm(off, ext, group.attrs, child)}</xdr:grpSpPr>"
        f"{''.join(body)}</xdr:grpSp>"
    )


FRAME: tuple[str, Box, str] = ("red", (0.0, 0.0, 1.0, 1.0), "")


def _inner(box: Box, attrs: str = "") -> tuple[str, Box, str]:
    return ("blue", box, attrs)


@dataclass(frozen=True)
class Case:
    """One workbook: the anchor kind and the group."""

    anchor: str  # twoCell, oneCell or absolute
    group: Group
    ext: tuple[int, int] = (W, H)  # a one-cell or absolute anchor's ext


QUARTER = (0.25, 0.5, 0.5, 0.25)
CASES: dict[str, Case] = {
    # Excel's own form: the group's frame is its anchor's box, children in sheet EMU.
    "identity": Case("twoCell", Group(children=(FRAME, _inner(QUARTER)))),
    # Child coordinates of another origin and scale: chExt twice the width, half the height.
    "child scale": Case("twoCell", Group(ch_off=(1_000_000, 500_000), ch_ext=(2 * W, H // 2),
                                         children=(FRAME, _inner(QUARTER)))),
    # The group's a:xfrm half its anchor's size, a quarter in: the anchor's box or the xfrm's.
    "xfrm half": Case("twoCell", Group(off=(OX + W // 4, OY + H // 4), ext=(W // 2, H // 2),
                                       children=(FRAME, _inner(QUARTER)))),
    # A child reaching past the child extent's right edge by a quarter: clipped or drawn.
    "child outside": Case("twoCell", Group(children=(FRAME, _inner((0.75, 0.25, 0.5, 0.25))))),
    # A zero child extent (children written as if it were the anchor's size).
    "chExt zero": Case("twoCell", Group(ch_ext=(0, 0), children=(FRAME, _inner(QUARTER)))),
    # A group in a group: the inner group takes the right half, its blue child the lower right
    # quarter of that (expected: 0.75, 0.5, 0.25, 0.5 of the outer).
    "nested": Case("twoCell", Group(children=(FRAME, ("", Nested(
        ch_off=(0, 0), ch_ext=(1000, 1000), off_box=(0.5, 0.0, 0.5, 1.0),
        children=(_inner((0.5, 0.5, 0.5, 0.5)),)), "")))),
    "flipH": Case("twoCell", Group(attrs=' flipH="1"',
                                   children=(FRAME, _inner((0.1, 0.5, 0.3, 0.25))))),
    "flipV": Case("twoCell", Group(attrs=' flipV="1"',
                                   children=(FRAME, _inner((0.25, 0.1, 0.5, 0.3))))),
    "rot 90": Case("twoCell", Group(attrs=' rot="5400000"',
                                    children=(FRAME, _inner((0.1, 0.1, 0.3, 0.2))))),
    "child hidden": Case("twoCell", Group(children=(FRAME, _inner(QUARTER, ' hidden="1"')))),
    # One-cell and absolute anchors whose ext is the reference's, the group's xfrm half of it.
    "oneCell xfrm half": Case("oneCell", Group(ext=(W // 2, H // 2),
                                               children=(FRAME, _inner(QUARTER)))),
    "absolute xfrm half": Case("absolute", Group(ext=(W // 2, H // 2),
                                                 children=(FRAME, _inner(QUARTER)))),
}  # fmt: skip


def _marker(col: int, row: int) -> str:
    return (
        f"<xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff>"
        f"<xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff>"
    )


def _anchor(kind: str, col: int, body: str, ext: tuple[int, int], x: int) -> str:
    if kind == "twoCell":
        return (
            f"<xdr:twoCellAnchor><xdr:from>{_marker(col, 2)}</xdr:from>"
            f"<xdr:to>{_marker(col + 4, 12)}</xdr:to>{body}<xdr:clientData/></xdr:twoCellAnchor>"
        )
    size = f'<xdr:ext cx="{ext[0]}" cy="{ext[1]}"/>'
    if kind == "oneCell":
        return (
            f"<xdr:oneCellAnchor><xdr:from>{_marker(col, 2)}</xdr:from>{size}{body}"
            "<xdr:clientData/></xdr:oneCellAnchor>"
        )
    return (
        f'<xdr:absoluteAnchor><xdr:pos x="{x}" y="{OY}"/>{size}{body}'
        "<xdr:clientData/></xdr:absoluteAnchor>"
    )


def drawing(case: Case) -> str:
    """The case's drawing part: the green reference at H3, then the group at B3."""
    ids = [1]
    green = _pic(100, "green", (OX + 6 * 609_600, OY, *case.ext))
    group = _group(case.group, None, ids)
    return (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<xdr:wsDr xmlns:xdr="{XDR}" xmlns:a="{A}" xmlns:r="{R}">'
        + _anchor(case.anchor, 7, green, case.ext, OX + 6 * 609_600)
        + _anchor(case.anchor, 1, group, case.ext, OX)
        + "</xdr:wsDr>"
    )


def _control() -> tuple[bytes, dict[str, str]]:
    """xlsxwriter's workbook with the three images, and color → the drawing's relationship id."""
    import xlsxwriter  # type: ignore[import-untyped]

    images = {"red": png(8, 8, RED), "green": png(8, 8, GREEN), "blue": png(8, 8, BLUE)}
    out = io.BytesIO()
    wb = xlsxwriter.Workbook(out, {"in_memory": True})
    ws = wb.add_worksheet("Data")
    for k, (color, data) in enumerate(images.items()):
        ws.insert_image(f"A{20 + 10 * k}", f"{color}.png", {"image_data": io.BytesIO(data)})
    wb.close()
    with zipfile.ZipFile(io.BytesIO(out.getvalue())) as z:
        rels = z.read(DRAWING_RELS).decode()
        ids = {}
        for rid, target in re.findall(r'Id="(rId\d+)"[^>]*Target="\.\./media/([^"]+)"', rels):
            color = next(c for c, d in images.items() if z.read(f"xl/media/{target}") == d)
            ids[color] = rid
    return out.getvalue(), ids


def files() -> dict[str, bytes]:
    """Each case's workbook."""
    control, ids = _control()
    out = {}
    for name, case in CASES.items():
        part = drawing(case)
        for color, rid in ids.items():
            part = part.replace(f'r:embed="{color}"', f'r:embed="{rid}"')
        buf = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(control)) as src, zipfile.ZipFile(buf, "w") as dst:
            for info in src.infolist():
                data = part.encode() if info.filename == DRAWING else src.read(info)
                dst.writestr(info, data, compress_type=zipfile.ZIP_DEFLATED)
        out[name] = buf.getvalue()
    return out


# Measuring -------------------------------------------------------------------------------------


def read_png(data: bytes) -> tuple[int, int, int, bytes]:
    """Width, height, bytes per pixel and the unfiltered rows of an 8-bit RGB or RGBA PNG."""
    if data[:8] != b"\x89PNG\r\n\x1a\n":
        raise ValueError("not a PNG")
    pos, idat = 8, bytearray()
    width = height = bpp = 0
    while pos < len(data):
        (length,) = struct.unpack(">I", data[pos : pos + 4])
        kind, body = data[pos + 4 : pos + 8], data[pos + 8 : pos + 8 + length]
        pos += 12 + length
        if kind == b"IHDR":
            width, height, depth, color, _, _, interlace = struct.unpack(">IIBBBBB", body)
            if depth != 8 or color not in (2, 6) or interlace:
                raise ValueError(f"unsupported PNG: depth {depth}, color {color}")
            bpp = 3 if color == 2 else 4
        elif kind == b"IDAT":
            idat += body
    raw = zlib.decompress(bytes(idat))
    stride = width * bpp
    rows = bytearray(stride * height)
    prev = bytearray(stride)
    for y in range(height):
        f = raw[y * (stride + 1)]
        line = bytearray(raw[y * (stride + 1) + 1 : (y + 1) * (stride + 1)])
        if f == 1:
            for i in range(bpp, stride):
                line[i] = (line[i] + line[i - bpp]) & 255
        elif f == 2:
            line = bytearray((a + b) & 255 for a, b in zip(line, prev, strict=True))
        elif f == 3:
            for i in range(stride):
                left = line[i - bpp] if i >= bpp else 0
                line[i] = (line[i] + ((left + prev[i]) >> 1)) & 255
        elif f == 4:
            for i in range(stride):
                a = line[i - bpp] if i >= bpp else 0
                b = prev[i]
                c = prev[i - bpp] if i >= bpp else 0
                p = a + b - c
                pa, pb, pc = abs(p - a), abs(p - b), abs(p - c)
                pred = a if pa <= pb and pa <= pc else b if pb <= pc else c
                line[i] = (line[i] + pred) & 255
        rows[y * stride : (y + 1) * stride] = line
        prev = line
    return width, height, bpp, bytes(rows)


def _classify(r: int, g: int, b: int) -> str | None:
    if r > 150 and g < 110 and b < 110 and r - max(g, b) > 90:
        return "red"
    if g > 120 and r < 110 and b < 130 and g - max(r, b) > 50:
        return "green"
    if b > 150 and r < 110 and g < 130 and b - max(r, g) > 80:
        return "blue"
    return None


def boxes(data: bytes) -> dict[str, tuple[int, int, int, int]]:
    """Color → the bounding box (left, top, width, height in pixels) of its largest region."""
    width, height, bpp, rows = read_png(data)
    masks: dict[str, set[int]] = {"red": set(), "green": set(), "blue": set()}
    for y in range(height):
        base = y * width * bpp
        for x in range(width):
            i = base + x * bpp
            color = _classify(rows[i], rows[i + 1], rows[i + 2])
            if color is not None:
                masks[color].add(y * width + x)
    regions: dict[str, list[tuple[int, int, int, int, int]]] = {}
    for color, mask in masks.items():
        seen: set[int] = set()
        found = regions.setdefault(color, [])
        for start in mask:
            if start in seen:
                continue
            region, stack = [], [start]
            seen.add(start)
            while stack:
                p = stack.pop()
                region.append(p)
                x = p % width
                for q in (p - width, p + width, p - 1 if x else -1, p + 1 if x < width - 1 else -1):
                    if q >= 0 and q in mask and q not in seen:
                        seen.add(q)
                        stack.append(q)
            if len(region) >= 50:
                xs = [p % width for p in region]
                ys = [p // width for p in region]
                box = (min(xs), min(ys), max(xs) - min(xs) + 1, max(ys) - min(ys) + 1)
                found.append((len(region), *box))
    out = {}
    for color in ("red", "green"):
        if regions[color]:
            out[color] = max(regions[color])[1:]
    if "red" in out:
        # The blue picture only where it can be: within the group's box grown by its own size
        # (a child may reach past the box); anything else of the color is the screen's.
        rl, rt, rw, rh = out["red"]
        near = [
            r
            for r in regions["blue"]
            if r[1] < rl + 2 * rw
            and r[1] + r[3] > rl - rw
            and r[2] < rt + 2 * rh
            and r[2] + r[4] > rt - rh
        ]
        if near:
            out["blue"] = max(near)[1:]
    return out


def _f(value: float) -> str:
    return f"{value:.3f}"


def measure_row(case: str, found: dict[str, tuple[int, int, int, int]]) -> list[str]:
    """The TSV row of one case's boxes."""
    green, red, blue = found.get("green"), found.get("red"), found.get("blue")
    row = [case, "drawn"] + [""] * 8
    if red is not None and green is not None:
        gl, gt, gw, gh = green
        rl, rt, rw, rh = red
        if CASES[case].anchor == "twoCell":
            row[2] = _f((rl - (gl - 1.5 * gw)) / gw)
        row[3:6] = [_f((rt - gt) / gh), _f(rw / gw), _f(rh / gh)]
    if red is not None and blue is not None:
        rl, rt, rw, rh = red
        bl, bt, bw, bh = blue
        row[6:10] = [_f((bl - rl) / rw), _f((bt - rt) / rh), _f(bw / rw), _f(bh / rh)]
    return row + [" ".join(map(str, b)) if b else "" for b in (green, red, blue)]


def measure(path: Path) -> str:
    """One screenshot's boxes."""
    return json.dumps(boxes(path.read_bytes()))


# Windows ---------------------------------------------------------------------------------------


def manifest(job_id: str) -> dict[str, object]:
    park = {"op": "view", "sheet": "Data", "zoom": 100, "select": "Data!Z200"}
    return {
        "schema": 1,
        "job_id": job_id,
        "package": "xlio",
        "purpose": "group_place: open workbooks holding a picture group under each anchor kind "
        "and capture the window at zoom 100, to measure where the group's pictures are drawn",
        "requires": REQUIRES,
        "limits": {"job_seconds": 900, "step_seconds": 120},
        "on_refused_open": "record",
        "audit": False,
        "workbooks": [
            {"file": f"case{k}.xlsx", "steps": [
                {"op": "open"}, park, {**park, "scroll_row": 1, "scroll_column": 1},
                {"op": "capture_window", "id": "shot", "name": f"case{k}.png"},
                {"op": "close", "save": False}]}
            for k in range(len(CASES))
        ],
    }  # fmt: skip


def write(job_id: str, out: Path) -> Path:
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    (folder / "job.json").write_text(json.dumps(manifest(job_id), indent=2) + "\n")
    for k, data in enumerate(files().values()):
        (folder / "files" / f"case{k}.xlsx").write_bytes(data)
    return folder


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/group_place.tsv`` and its manifest, from a job and its result."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    if header["manifest_sha256"] != _sha256(job / "job.json"):
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    lines = []
    for k, (case, wb) in enumerate(zip(CASES, outcome["workbooks"], strict=True)):
        steps = wb["steps"]
        if steps[0]["status"] != "ok":
            error = str(steps[0].get("result") or steps[0]["status"])[:200]
            lines.append("\t".join([case, "refused", error] + [""] * (len(COLUMNS) - 3)))
            continue
        shot = next(result.rglob(f"case{k}.png"))
        lines.append("\t".join(measure_row(case, boxes(shot.read_bytes()))))
        print(lines[-1], flush=True)
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    head = [
        f"# suite: {SUITE}",
        "# generator: capture/group_place.py",
        f"# method: the job beside this file ({SUITE}.job.json) opens each workbook, views it at",
        "#   zoom 100 scrolled to A1, and captures Excel's window; each color's largest region",
        "#   measured (capture/group_place.py)",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        "\t".join(COLUMNS),
    ]
    WINDOWS.mkdir(exist_ok=True)
    out = WINDOWS / f"{SUITE}.tsv"
    write_capture(out, head + lines)
    (WINDOWS / f"{SUITE}.job.json").write_bytes((job / "job.json").read_bytes())
    return out


# Mac -------------------------------------------------------------------------------------------


def mac() -> Path:
    """The Mac twin: ``tests/captures/group_place.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    shots = HERE / "build" / SUITE
    shots.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, data) in enumerate(files().items()):
        src = CONTAINER / f"xlio_group_place_{k}.xlsx"
        shot = shots / f"case{k}.png"
        shot.unlink(missing_ok=True)
        try:
            src.write_bytes(data)
            run = subprocess.run(
                ["osascript", str(HERE / "screen_shot.applescript"), str(src), str(shot)],
                capture_output=True, text=True, timeout=120,
            )  # fmt: skip
        finally:
            src.unlink(missing_ok=True)
        if run.returncode != 0 or not shot.exists():
            error = (run.stderr.strip().splitlines() or ["no screenshot"])[-1][:200]
            lines.append("\t".join([case, "refused", error] + [""] * (len(COLUMNS) - 3)))
        else:
            lines.append("\t".join(measure_row(case, boxes(shot.read_bytes()))))
        print(lines[-1], flush=True)
    head = [
        f"# suite: {SUITE} (capture/group_place.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each workbook opened with alerts off, "
        "viewed at zoom 100 scrolled to A1, the main display captured (screen_shot.applescript); "
        "each color's largest region measured; a refused open records Excel's error",
        "\t".join(COLUMNS),
    ]
    out_path = CAPTURES / f"{SUITE}.tsv"
    write_capture(out_path, head + lines)
    return out_path


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the Mac twin in Excel for Mac"),
        "measure": (measure, ["png:path"], "measure one screenshot's boxes"),
    })  # fmt: skip
