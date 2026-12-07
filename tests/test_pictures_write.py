"""Pictures added through ``xlio.edit.Sheet.add_picture``, and ``xlio.edit.image_size``.

Capture ``picture_add`` (Excel for Mac) holds what Excel wrote for pictures it inserted by its
Insert > Picture dialog and by script. Given each picture's place as Excel measured it, the drawing
part xlio writes equals Excel's but for the random ``a16:creationId``; the relationships, content
types and media are Excel's too. A JPEG and a TIFF are compared by their parts' names and types
(their bytes came from ``sips``, which runs on macOS only).
"""

from __future__ import annotations

import hashlib
import re
import shutil
import struct
import zipfile
import zlib
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")
from capture import picture_add, picture_types

import xlio
import xlio.edit
from xlio import Anchor, Marker
from xlio.edit import PictureBox, image_size

CAPTURE = Path(__file__).parent / "captures" / "picture_add.tsv"
GUID = re.compile(r"\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}")
JPEG = (b"\xff\xd8\xff\xe0" + struct.pack(">H", 16) + b"JFIF\x00\x01\x01\x01"
        + struct.pack(">HH", 72, 72) + b"\x00\x00"
        + b"\xff\xc0" + struct.pack(">HBHHB", 11, 8, 20, 40, 1) + b"\x01\x11\x00"
        + b"\xff\xd9")  # fmt: skip
TIFF = (b"II*\x00" + struct.pack("<I", 8) + struct.pack("<H", 2)
        + struct.pack("<HHII", 256, 3, 1, 40) + struct.pack("<HHII", 257, 3, 1, 20)
        + struct.pack("<I", 0))  # fmt: skip


def _records(case: str) -> dict[tuple[str, str], str]:
    rows = [line.split("\t") for line in CAPTURE.read_text("utf-8").splitlines()]
    return {(r[1], r[2]): r[3].replace("\\r\\n", "\r\n") for r in rows if r[0] == case}


def _boxes(drawing: str) -> list[tuple[PictureBox, bool]]:
    """Each picture's box as Excel wrote it, and whether its aspect is locked."""
    out = []
    for anchor in re.findall(r"<xdr:twoCellAnchor\b.*?</xdr:twoCellAnchor>", drawing, re.S):
        edit_as = re.search(r'editAs="(\w+)"', anchor)
        corners = []
        for name in ("from", "to"):
            pattern = (rf"<xdr:{name}><xdr:col>(\d+)</xdr:col><xdr:colOff>(\d+)</xdr:colOff>"
                       r"<xdr:row>(\d+)</xdr:row><xdr:rowOff>(\d+)</xdr:rowOff>")  # fmt: skip
            m = re.search(pattern, anchor)
            assert m is not None
            corners.append(Marker(*(int(x) for x in m.groups())))
        off = re.search(r'<a:off x="(\d+)" y="(\d+)"/><a:ext cx="(\d+)" cy="(\d+)"/>', anchor)
        assert off is not None
        left, top, width, height = (int(x) for x in off.groups())
        kind = edit_as[1] if edit_as else None
        box = PictureBox(Anchor("twoCell", corners[0], corners[1], edit_as=kind),  # type: ignore[arg-type]
                         left, top, width, height)  # fmt: skip
        out.append((box, 'noChangeAspect="1"' in anchor))
    return out


def _parts(path: Path) -> dict[str, bytes]:
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


CASES = {"ui png": "png", "script png": "png", "script png twice": "png",
         "script png at D5": "png", "script gif": "gif"}  # fmt: skip


@pytest.mark.parametrize("case", list(CASES))
def test_a_picture_is_written_as_excel_writes_it(tmp_path, case):
    excel = _records(case)
    drawing = excel["part", "xl/drawings/drawing1.xml"]
    image = picture_add.png() if CASES[case] == "png" else picture_add.gif()
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    picture_add._base(base)
    with xlio.edit.open(base, platform="mac") as package:
        sheet = package.sheet("Data")
        ids = [sheet.add_picture(image, box=box, lock_aspect=locked)
               for box, locked in _boxes(drawing)]  # fmt: skip
        package.save(out)
    parts = _parts(out)
    ours = parts["xl/drawings/drawing1.xml"].decode()
    assert GUID.sub("{}", ours) == GUID.sub("{}", drawing)
    assert ids == [int(i) for i in re.findall(r'cNvPr id="(\d+)"', drawing)]
    assert (
        parts["xl/drawings/_rels/drawing1.xml.rels"].decode()
        == excel["part", "xl/drawings/_rels/drawing1.xml.rels"]
    )
    media = {n for n in parts if n.startswith("xl/media/")}
    assert media == {k for kind, k in excel if kind == "media"}
    sheet_xml = parts["xl/worksheets/sheet1.xml"].decode()
    assert excel["sheet", "drawing"] in sheet_xml
    types = parts["[Content_Types].xml"].decode()
    for default in re.findall(r"<Default [^>]*/>", excel["types", ""]):
        assert default in types
    assert '<Override PartName="/xl/drawings/drawing1.xml"' in types


@pytest.mark.parametrize(("case", "image"), [("script jpeg", JPEG), ("script tiff", TIFF)])
def test_jpeg_and_tiff_are_kept_as_they_are(tmp_path, case, image):
    excel = _records(case)
    ((box, locked),) = _boxes(excel["part", "xl/drawings/drawing1.xml"])
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    picture_add._base(base)
    with xlio.edit.open(base) as package:
        package.sheet("Data").add_picture(image, box=box, lock_aspect=locked)
        package.save(out)
    parts = _parts(out)
    (name,) = [k for kind, k in excel if kind == "media"]
    assert parts[name] == image
    extension = name.rsplit(".", 1)[1]
    default = re.search(rf'<Default Extension="{extension}" ContentType="[^"]*"/>',
                        excel["types", ""])  # fmt: skip
    assert default is not None
    assert default[0] in parts["[Content_Types].xml"].decode()


def test_a_picture_reads_back(tmp_path):
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    picture_add._base(base)
    box = PictureBox(Anchor("oneCell", Marker(2, 0, 3, 0), ext=(254000, 127000)),
                     2000000, 600000, 254000, 127000)  # fmt: skip
    with xlio.edit.open(base) as package:
        package.sheet("Data").add_picture(picture_add.png(), box=box, description="A blue box")
        package.save(out)
    with xlio.open(out) as wb:
        drawing = wb["Data"].drawing
    assert drawing is not None
    (picture,) = drawing.objects
    assert picture.anchor.kind == "oneCell"
    assert picture.anchor.ext == (254000, 127000)
    assert (picture.id, picture.name, picture.description) == (3, "Picture 2", "A blue box")
    assert picture.picture is not None
    assert picture.picture.embed_part == "xl/media/image1.png"


@pytest.mark.parametrize(
    ("image", "message"),
    [(picture_add.bmp(), "BMP"), (b"RIFF\x1e\x00\x00\x00WEBPVP8L", "WebP"),
     (b"<svg xmlns='http://www.w3.org/2000/svg'/>", "not a picture")],
)  # fmt: skip
def test_other_types_are_refused(tmp_path, image, message):
    base = tmp_path / "base.xlsx"
    picture_add._base(base)
    box = PictureBox(Anchor("absolute", pos=(0, 0), ext=(10, 10)), 0, 0, 10, 10)
    with xlio.edit.open(base) as package, pytest.raises(ValueError, match=message):
        package.sheet("Data").add_picture(image, box=box)


def test_a_box_is_checked():
    with pytest.raises(ValueError, match="without its places"):
        PictureBox(Anchor("twoCell", Marker(0, 0, 0, 0)), 0, 0, 1, 1)
    with pytest.raises(ValueError, match="whole EMUs"):
        PictureBox(Anchor("absolute", pos=(0, 0), ext=(1, 1)), -1, 0, 1, 1)


def _png_with_dpi(dpi: int) -> bytes:
    data = picture_add.png()
    per_meter = round(dpi / 0.0254)
    body = b"pHYs" + struct.pack(">IIB", per_meter, per_meter, 1)
    chunk = struct.pack(">I", 9) + body + struct.pack(">I", zlib.crc32(body))
    return data[:33] + chunk + data[33:]


def test_image_size():
    assert image_size(picture_add.png()) == (40, 20, None, None)
    width, height, x, y = image_size(_png_with_dpi(144))
    assert (width, height, round(x), round(y)) == (40, 20, 144, 144)
    assert image_size(picture_add.gif()) == (30, 10, None, None)
    assert image_size(JPEG) == (40, 20, 72.0, 72.0)
    assert image_size(TIFF) == (40, 20, None, None)
    assert image_size(picture_types.wmf()) == (40, 20, 96.0, 96.0)
    # an EMF: its frame in its device's pixels, rounded up; Excel for Windows draws them at 96
    # dpi (390525 x 200025 EMU, tests/captures/windows/picture_add.tsv; 771525 x 390525 EMU for
    # the frame twice as large, capture picture_routes)
    assert image_size(picture_types.emf()) == (41, 21, None, None)
    from capture import picture_dpi

    assert image_size(picture_dpi.emf()) == (81, 41, None, None)
    assert (41 * 9525, 21 * 9525, 81 * 9525, 41 * 9525) == (390525, 200025, 771525, 390525)
    with pytest.raises(ValueError, match="placeable"):
        image_size(picture_types.wmf()[22:])


TYPES = Path(__file__).parent / "captures" / "picture_types.tsv"


@pytest.mark.parametrize(("case", "make"), [("script emf", picture_types.emf),
                                             ("script wmf", picture_types.wmf)])  # fmt: skip
def test_emf_and_wmf_are_written_as_excel_writes_them(tmp_path, case, make):
    """Capture ``picture_types``: kept byte for byte, ``image/x-emf`` and ``image/x-wmf``."""
    rows = [line.split("\t") for line in TYPES.read_text("utf-8").splitlines()]
    excel = {(r[1], r[2]): r[3].replace("\\r\\n", "\r\n") for r in rows if r[0] == case}
    inputs = {r[2]: r[3] for r in rows if r[:2] == ["inputs", "media"]}
    image = make()
    kind = case.split()[1]
    assert inputs[kind] == f"{len(image)} {hashlib.sha256(image).hexdigest()}"
    drawing = excel["part", "xl/drawings/drawing1.xml"]
    ((box, locked),) = _boxes(drawing)
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    picture_add._base(base)
    with xlio.edit.open(base, platform="mac") as package:
        package.sheet("Data").add_picture(image, box=box, lock_aspect=locked)
        package.save(out)
    parts = _parts(out)
    assert GUID.sub("{}", parts["xl/drawings/drawing1.xml"].decode()) == GUID.sub("{}", drawing)
    (name,) = [k for kind_, k in excel if kind_ == "media"]
    assert parts[name] == image
    assert excel["media", name] == f"{len(image)} {hashlib.sha256(image).hexdigest()}"
    for default in re.findall(r"<Default [^>]*/>", excel["types", ""]):
        assert default in parts["[Content_Types].xml"].decode()


WINDOWS = Path(__file__).parent / "captures" / "windows" / "picture_add.tsv"


def _windows(case: str) -> dict[tuple[str, str], str]:
    rows = [line.split("\t") for line in WINDOWS.read_text("utf-8").splitlines()]
    return {(r[1], r[2]): r[3].replace("\\r\\n", "\r\n") for r in rows if r[0] == case}


@pytest.mark.parametrize(
    ("case", "make"),
    [("ui png", picture_add.png), ("script png", picture_add.png),
     ("script png twice", picture_add.png), ("script gif", picture_add.gif),
     ("script emf", picture_types.emf), ("script wmf", picture_types.wmf)],
)  # fmt: skip
def test_a_picture_is_written_as_excel_for_windows_writes_it(tmp_path, case, make):
    """The Windows capture: given its places, the drawing part is Excel's but for creation ids."""
    excel = _windows(case)
    drawing = excel["part", "xl/drawings/drawing1.xml"]
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    picture_add._base(base)
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        for box, locked in _boxes(drawing):
            sheet.add_picture(make(), box=box, lock_aspect=locked)
        package.save(out)
    parts = _parts(out)
    assert GUID.sub("{}", parts["xl/drawings/drawing1.xml"].decode()) == GUID.sub("{}", drawing)
    assert {n for n in parts if n.startswith("xl/media/")} == {
        k for kind, k in excel if kind == "media"
    }


def test_a_picture_beside_another_object_takes_the_next_id_but_one(tmp_path):
    """The Windows capture: beside a text box of id 2, the picture is id 4, "Picture 3"."""
    from capture import picture_win

    excel = _windows("beside a text box")
    drawing = excel["part", "xl/drawings/drawing1.xml"]
    pictures = re.findall(r"<xdr:twoCellAnchor\b(?:(?!</xdr:twoCellAnchor>).)*?<xdr:pic>.*?"
                          r"</xdr:twoCellAnchor>", drawing, re.S)  # fmt: skip
    (theirs,) = pictures
    ((box, locked),) = _boxes(theirs)
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    picture_win._textbox(base)
    with xlio.edit.open(base) as package:
        assert package.sheet("Data").add_picture(picture_add.png(), box=box,
                                                 lock_aspect=locked) == 4  # fmt: skip
        package.save(out)
    ours = _parts(out)["xl/drawings/drawing1.xml"].decode()
    mine = re.findall(r"<xdr:twoCellAnchor\b(?:(?!</xdr:twoCellAnchor>).)*?<xdr:pic>.*?"
                      r"</xdr:twoCellAnchor>", ours, re.S)  # fmt: skip
    assert [GUID.sub("{}", m) for m in mine] == [GUID.sub("{}", theirs)]


def test_one_image_on_two_sheets_is_one_part(tmp_path):
    """The Windows capture: each sheet's drawing from id 3, one media part for both."""
    from capture import picture_win

    excel = _windows("two sheets")
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    picture_win._two(base)
    with xlio.edit.open(base) as package:
        for sheet, part in (("Data", "drawing1"), ("Other", "drawing2")):
            ((box, locked),) = _boxes(excel["part", f"xl/drawings/{part}.xml"])
            package.sheet(sheet).add_picture(picture_add.png(), box=box, lock_aspect=locked)
        package.save(out)
    parts = _parts(out)
    for part in ("drawing1", "drawing2"):
        name = f"xl/drawings/{part}.xml"
        assert GUID.sub("{}", parts[name].decode()) == GUID.sub("{}", excel["part", name])
        rels = f"xl/drawings/_rels/{part}.xml.rels"
        assert parts[rels].decode() == excel["part", rels]
    assert [n for n in parts if n.startswith("xl/media/")] == ["xl/media/image1.png"]


def _picture_dpi_blip(case: str) -> str:
    path = Path(__file__).parent / "captures" / "picture_dpi.tsv"
    for line in path.read_text(encoding="utf-8").splitlines():
        name, kind, index, xml = [*line.split("\t"), "", "", ""][:4]
        if name == case and kind == "part" and index == "xl/drawings/drawing1.xml":
            found = re.search(r"<a:blip\b.*?</a:blip>", xml)
            assert found is not None
            return found[0]
    raise AssertionError(case)


# capture picture_dpi makes its JPEGs with macOS's sips
NEEDS_SIPS = pytest.mark.skipif(shutil.which("sips") is None, reason="needs macOS's sips")


@NEEDS_SIPS
@pytest.mark.parametrize("case", ["png 300", "jpeg jfif 300"])
def test_a_print_mark_is_written_as_excel_for_mac_writes_it(tmp_path, case):
    from capture import picture_dpi

    kind = picture_dpi.CASES[case][1]
    images = picture_dpi.images(tmp_path)
    image = images[case].read_bytes()
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    picture_add._base(base)
    box = PictureBox(Anchor("oneCell", Marker(1, 0, 1, 0), ext=(114300, 50800)),
                     0, 0, 114300, 50800)  # fmt: skip
    with xlio.edit.open(base) as package:
        package.sheet("Data").add_picture(image, box=box, cstate="print")
        package.save(out)
    with zipfile.ZipFile(out) as z:
        drawing = z.read("xl/drawings/drawing1.xml").decode()
        media = z.read(f"xl/media/image1.{'png' if kind == 'png' else 'jpg'}")
    blip = re.search(r"<a:blip\b.*?</a:blip>", drawing)
    assert blip is not None
    assert blip[0] == _picture_dpi_blip(case)
    assert media == image  # kept as given, as Excel for Mac kept it


@NEEDS_SIPS
def test_exif_resolution_comes_before_jfif(tmp_path):
    from capture import picture_dpi

    images = picture_dpi.images(tmp_path)
    assert image_size(images["jpeg jfif 72 exif 300"].read_bytes()) == (40, 20, 300.0, 300.0)
    assert image_size(images["jpeg exif 300"].read_bytes()) == (40, 20, 300.0, 300.0)
    assert image_size(images["jpeg jfif 219"].read_bytes()) == (40, 20, 219.0, 219.0)


def _dialog_pictures() -> list[tuple[str, str, tuple[int, int], bool, tuple[int, int], str, str]]:
    """Each raster picture the Insert Picture dialog inserted in the picture captures: the file,
    the case, its pixels, whether Excel marked it, its size in EMU, the input's size and hash
    (empty where the capture does not record it) and the stored media part's."""
    from capture import picture_bands, picture_edges

    pixels: dict[str, dict[str, tuple[int, int]]] = {
        "picture_dpi": dict.fromkeys(("png 96", "png 219", "png 220", "png 300", "jpeg jfif 219",
                                      "jpeg jfif 220", "jpeg jfif 300", "jpeg exif 300",
                                      "jpeg jfif 72 exif 300"), (40, 20)),
        "picture_routes": {f"dialog {k} {d}": (200, 100) for k in ("png", "jfif", "exif", "tiff")
                           for d in (96, 219, 220, 300)},
        "picture_marks": {f"{k} {d}": (200, 100) for k in ("png", "jfif")
                          for d in (120, 150, 180, 200, 210, 230, 240, 250, 260, 270, 280, 290)},
    }  # fmt: skip
    for module in (picture_bands, picture_edges):
        pixels[module.SUITE] = {
            c: (w, h) for c, (_, _, w, h, _) in (module.MAC | module.WINDOWS).items()
        }
    found = []
    captures = Path(__file__).parent / "captures"
    for suite, cases in pixels.items():
        for path in (captures / f"{suite}.tsv", captures / "windows" / f"{suite}.tsv"):
            rows = [line.split("\t") for line in path.read_text("utf-8").splitlines()
                    if not line.startswith("#")]  # fmt: skip
            inputs = {r[2]: r[3] for r in rows if r[:2] == ["inputs", "media"]}
            for case, size in cases.items():
                part = [
                    r[3]
                    for r in rows
                    if r[0] == case and r[1:3] == ["part", "xl/drawings/drawing1.xml"]
                ]
                media = [r[3] for r in rows if r[0] == case and r[1] == "media"]
                if not part:
                    continue
                ext = re.search(r'<a:ext cx="(\d+)" cy="(\d+)"', part[0])
                assert ext is not None
                marked = 'cstate="print"' in part[0]
                emu = (int(ext[1]), int(ext[2]))
                where = f"{path.parent.name}/{suite}"
                found.append((where, case, size, marked, emu, inputs.get(case, ""), media[0]))
    return found


def test_excel_marks_a_picture_shown_at_220_5_ppi_or_more():
    """The rule ``add_picture`` states: the dialog marks a picture whose resolution as shown, its
    pixels over its size, is 220.5 ppi or more across or down (captures ``picture_dpi``,
    ``picture_routes``, ``picture_marks``, ``picture_bands`` and ``picture_edges``)."""
    pictures = _dialog_pictures()
    assert len(pictures) > 60
    for where, case, (width, height), marked, (cx, cy), _, _ in pictures:
        shown = max(width * 914400 / cx, height * 914400 / cy)
        assert marked == (shown >= 220.5), (where, case, shown)


def test_excel_stores_a_marked_picture_as_given_unless_it_can_store_less():
    """Where the capture records the input: a picture not marked is stored as given; a marked one
    as given, or as a smaller part."""
    checked = 0
    for where, case, _, marked, _, given, stored in _dialog_pictures():
        if not given:
            continue
        checked += 1
        if not marked:
            assert stored == given, (where, case)
        else:
            assert stored == given or int(stored.split()[0]) < int(given.split()[0]), (where, case)
    assert checked > 30
