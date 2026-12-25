"""Binary workbooks (``.xlsb``) built record by record, for the tests ([MS-XLSB] 2.4)."""

from __future__ import annotations

import io
import struct
import zipfile

DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
TYPES = "http://schemas.openxmlformats.org/package/2006/content-types"
NONE = 0xFFFFFFFF
ERROR_NAME = b"\x1c\x1d"  # the formula of a function newer than the format


def record(kind: int, data: bytes = b"") -> bytes:
    """A record: its type in one or two bytes, its size in one to four, its data."""
    head = bytes([kind]) if kind < 0x80 else bytes([kind & 0x7F | 0x80, kind >> 7])
    size, left = b"", len(data)
    while True:
        size += bytes([left & 0x7F | (0x80 if left > 0x7F else 0)])
        left >>= 7
        if not left:
            return head + size + data


def text(value: str | None) -> bytes:
    """A string behind its 32-bit count."""
    if value is None:
        return struct.pack("<I", NONE)
    data = value.encode("utf-16-le", "surrogatepass")
    return struct.pack("<I", len(data) // 2) + data


def formula(tokens: bytes, extra: bytes = b"") -> bytes:
    return struct.pack("<I", len(tokens)) + tokens + struct.pack("<I", len(extra)) + extra


def row(number: int, flags: bytes = b"\0\0\0") -> bytes:
    """The start of row ``number``, 0-based."""
    return record(0, struct.pack("<IIH", number, 0, 300) + flags + struct.pack("<I", 0))


def cell(kind: int, column: int, value: bytes = b"", style: int = 0) -> bytes:
    return record(kind, struct.pack("<II", column, style) + value)


def number(column: int, value: float, style: int = 0) -> bytes:
    return cell(5, column, struct.pack("<d", value), style)


def computed(column: int, value: float, tokens: bytes, extra: bytes = b"", flags: int = 0) -> bytes:
    """A cell with a formula whose last value is a number."""
    return cell(9, column, struct.pack("<dH", value, flags) + formula(tokens, extra))


def kept_with(column: int, value: float, anchor: tuple[int, int]) -> bytes:
    """A cell whose formula is kept with the one at ``anchor`` (row, column)."""
    tokens = b"\x01" + struct.pack("<I", anchor[0])
    return computed(column, value, tokens, struct.pack("<I", anchor[1]))


def box(first: int, last: int, left: int, right: int) -> bytes:
    return struct.pack("<IIII", first, last, left, right)


def ref(row: int, column: int, *, relative: bool = True, token: int = 0x44) -> bytes:
    """A reference to a cell."""
    return struct.pack("<BIH", token, row, column | (0xC000 if relative else 0))


def name(
    label: str, tokens: bytes, *, flags: int = 0, scope: int = NONE, comment: str | None = None
) -> bytes:
    data = struct.pack("<IBI", flags, 0, scope) + text(label) + formula(tokens) + text(comment)
    return record(39, data + (text(None) * 4 if flags & 8 else b""))


def font(label: str = "Calibri", *, height: int = 220, flags: int = 0, weight: int = 400,
         color: bytes = b"\x07\x01\0\0\0\0\0\xff", scheme: int = 2) -> bytes:  # fmt: skip
    head = struct.pack("<HHHHBBBB", height, flags, weight, 0, 0, 2, 0, 0)
    return record(43, head + color + bytes([scheme]) + text(label))


def cell_format(parent: int = 0, number: int = 0, font: int = 0, bits: int = 0x1010,
applied: int = 0,
                rotation: int = 0, indent: int = 0, fill: int = 0,
                border: int = 0) -> bytes:  # fmt: skip
    return record(47, struct.pack("<HHHHHBBHH", parent, number, font, fill, border, rotation,
    indent,
                                  bits, applied))  # fmt: skip


def color(kind: int, index: int = 0xFF, *, rgb: str = "000000", tint: float = 0.0) -> bytes:
    """A color: 0 automatic, 1 of the palette, 2 by value, 3 of the theme."""
    head = struct.pack("<BBh", kind << 1 | 1, index, round(tint * 0x7FFF))
    return head + bytes.fromhex(rgb) + b"\xff"


def fill(
    pattern: int,
    front: bytes = color(1, 0x40),
    back: bytes = color(1, 0x41),
    *,
    path: bool = False,
    angle: float = 0.0,
    edges: tuple[float, float, float, float] = (0.0, 0.0, 0.0, 0.0),
    stops: list[tuple[bytes, float]] | None = None,
) -> bytes:
    """A fill; ``edges`` are a gradient's left, right, top and bottom."""
    held = stops or []
    data = struct.pack("<I", pattern) + front + back + struct.pack("<Iddddd", path, angle, *edges)
    data += struct.pack("<I", len(held))
    return record(45, data + b"".join(c + struct.pack("<d", at) for c, at in held))


def border(lines: int, **sides: tuple[int, bytes]) -> bytes:
    """A border; ``lines`` says which diagonals: 1 down, 2 up."""
    none = (0, color(0))
    held = [sides.get(s, none) for s in ("top", "bottom", "left", "right", "diagonal")]
    return record(46, bytes([lines]) + b"".join(struct.pack("<H", k) + c for k, c in held))


def differential(*properties: tuple[int, bytes]) -> bytes:
    """A differential format: each property a type and its data."""
    held = b"".join(struct.pack("<HH", k, 4 + len(d)) + d for k, d in properties)
    return record(507, struct.pack("<HHH", 0x8000, 0, len(properties)) + held)


def sheet(cells: bytes, after: bytes = b"", before: bytes = b"") -> bytes:
    return b"".join((record(129), before, record(145), cells, record(146), after, record(130)))


def selected(pane: int, row: int, column: int, *ranges: bytes, which: int = 0) -> bytes:
    """A selection: its pane (0 to 3), its active cell, its ranges."""
    data = struct.pack("<IIIII", pane, row, column, which, len(ranges))
    return record(152, data + b"".join(ranges))


def view(
    *inside: bytes,
    flags: int = 0x39C,
    kind: int = 0,
    top: tuple[int, int] = (0, 0),
    grid: int = 64,
    zooms: tuple[int, int, int, int] = (100, 0, 0, 0),
    window: int = 0,
) -> bytes:
    """A window's view of a sheet: ``flags`` as Excel writes them for a new one."""
    data = struct.pack("<HIIIBBHHHHHI", flags, kind, *top, grid, 0, 0, *zooms, window)
    return record(137, data) + b"".join(inside) + record(138)


def views(*items: bytes) -> bytes:
    return record(133) + b"".join(items) + record(134)


def usual(height: int = 300, *, width: int = NONE, base: int = 8, flags: int = 0,
          levels: tuple[int, int] = (0, 0)) -> bytes:  # fmt: skip
    """A sheet's default sizes: the row height in twentieths of a point."""
    return record(485, struct.pack("<IHHHBB", width, base, height, flags, *levels))


def columns(*items: tuple[int, int, int, int, int]) -> bytes:
    """Column ranges, each its first and last column, width in 256ths, style and flags."""
    held = b"".join(record(60, struct.pack("<IIIIH", *i)) for i in items)
    return record(390) + held + record(391)


def sheet_properties(flags: int = 0x204C9, tab: bytes = b"\1" + b"\0" * 7,
                     code: str = "") -> bytes:  # fmt: skip
    rest = tab + struct.pack("<II", NONE, NONE) + text(code)
    return record(147, struct.pack("<I", flags)[:3] + rest)


def iso(hashed: bytes, salt: bytes = b"salt", algorithm: str = "SHA-512") -> bytes:
    """A password's hash, its salt and its algorithm."""
    parts = (struct.pack("<I", len(p)) + p for p in (hashed, salt))
    return b"".join(parts) + text(algorithm)


def protected(password: int = 0, locked: int = 1, allowed: tuple[int, ...] = ()) -> bytes:
    """A sheet's protection: ``allowed`` are the permissions (0 to 14) that are given."""
    held = [locked, *(int(k in allowed) for k in range(15))]
    return record(535, struct.pack("<H16I", password, *held))


def styles(
    fonts: bytes = b"", formats: bytes = b"", cells: bytes = b"", after: bytes = b""
) -> bytes:
    return b"".join(
        (record(278), record(615), formats, record(616), record(611), font(), fonts, record(612),
         record(626), cell_format(0xFFFF), record(627), record(617), cell_format(), cells,
         record(618), after, record(279))
    )  # fmt: skip


def strings(*items: bytes) -> bytes:
    """The shared strings: each item a string as :func:`plain` or a rich one's bytes."""
    head = record(159, struct.pack("<II", len(items), len(items)))
    return head + b"".join(record(19, i) for i in items) + record(160)


def plain(value: str) -> bytes:
    return b"\0" + text(value)


def related(*entries: tuple[str, str, str]) -> bytes:
    """A relationships part: each an id, a type (its last word, or whole) and a target."""
    body = "".join(
        f'<Relationship Id="{i}" Type="{t if ":" in t else f"{DOC}/{t}"}" Target="{to}"'
        + (' TargetMode="External"' if "://" in to else "")
        + "/>"
        for i, t, to in entries
    )
    return f'<Relationships xmlns="{PKG}">{body}</Relationships>'.encode()


def workbook(
    *sheets: tuple[str, int],
    links: bytes = b"",
    names: bytes = b"",
    after: bytes = b"",
    properties: int = 0,
) -> bytes:
    """The workbook part: each sheet a name and a state."""
    listed = b"".join(
        record(156, struct.pack("<II", state, k) + text(f"rId{k}") + text(label))
        for k, (label, state) in enumerate(sheets, 1)
    )
    version = b"\0" * 16 + text("xl") + text("7") + text("7") + text("11108")
    return b"".join(
        (record(131), record(128, version), record(153, struct.pack("<II", properties,
        0) + text("")),
         record(143), listed, record(144), links, names,
         record(157, struct.pack("<IIIdIH", 191029, 1, 100, 0.001, 1, 0x6A)), after, record(132))
    )  # fmt: skip


def package(
    *cells: bytes,
    book: bytes | None = None,
    shared: bytes | None = None,
    look: bytes | None = None,
    parts: dict[str, bytes] | None = None,
    more: tuple[tuple[str, str, str], ...] = (),
) -> bytes:
    """A workbook whose sheets are ``cells`` (each a sheet part's bytes)."""
    named = tuple((f"Sheet{k}", 0) for k in range(1, len(cells) + 1))
    main = "application/vnd.ms-excel.sheet.binary.macroEnabled.main"
    held: dict[str, bytes] = {
        "[Content_Types].xml": (
            f'<Types xmlns="{TYPES}"><Default Extension="bin" ContentType="{main}"/>'
            '<Default Extension="xml" ContentType="application/xml"/></Types>'
        ).encode(),
        "_rels/.rels": related(("rId1", "officeDocument", "xl/workbook.bin")),
        "xl/workbook.bin": book or workbook(*named),
    }
    links = [(f"rId{k}", "worksheet", f"worksheets/sheet{k}.bin") for k in range(1, len(cells) + 1)]
    for k, data in enumerate(cells, 1):
        held[f"xl/worksheets/sheet{k}.bin"] = data
    held["xl/styles.bin"] = look or styles()
    links.append(("rId90", "styles", "styles.bin"))
    if shared is not None:
        held["xl/sharedStrings.bin"] = shared
        links.append(("rId91", "sharedStrings", "sharedStrings.bin"))
    held["xl/_rels/workbook.bin.rels"] = related(*links, *more)
    held.update(parts or {})
    return packed(held)


def packed(parts: dict[str, bytes]) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for label, data in parts.items():
            z.writestr(label, data)
    return out.getvalue()
