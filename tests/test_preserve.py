"""What ``patch`` leaves alone: every part it does not edit, byte for byte, in Excel's own files.

Each workbook in ``tests/files/excel/`` was saved by Excel (``capture/fixtures.py``). Between them
they hold pictures (PNG and SVG, in cells and over them), a chart, a text box, notes, threaded
comments, rich values, ``metadata.xml``, tables, conditional formats in both forms, validation in
both forms, sparklines, a dynamic array, an in-cell checkbox, a form-control button, a
calculation chain and a VBA project (``vba_fixture.xlsm``, made in Excel for Windows). Each is
patched with a value edit (an existing constant), a formula edit and a text edit (cells in new
rows), with and without ``full_calc_on_load``; then:

- the package holds the same parts in the same order, and every part but the edited sheet, the
  shared strings and, with ``full_calc_on_load``, the workbook part, is stored exactly as it was:
  the same compressed bytes, method and checksum;
- the text goes to the shared strings, as Excel writes it (capture ``string_apply``): an
  identical plain entry reused or a new one appended, ``count`` and ``uniqueCount`` set, every
  other byte as it was; a workbook without shared strings gains the part, after every other,
  with its relationship and content type;
- the edited sheet differs only in the edited cells, their rows' ``spans`` hints (dropped), the
  row added to hold the new one and its ``<dimension>``, widened to hold the new cells as Excel
  writes it (``tests/captures/windows/sheet_extent.tsv``);
- the workbook part differs only by ``fullCalcOnLoad="1"`` on ``<calcPr>``.
"""

from __future__ import annotations

import re
import struct
import zipfile
from pathlib import Path

import pytest

import xlio

EXCEL = Path(__file__).parent / "files" / "excel"
WORKBOOKS = sorted([*EXCEL.glob("*.xlsx"), *EXCEL.glob("*.xlsm")])
FEATURES = {
    "xl/media/": "picture",
    "xl/charts/": "chart",
    "xl/drawings/drawing": "drawing (shapes, text boxes, anchors)",
    "xl/drawings/vmlDrawing": "VML (notes, form controls)",
    "xl/comments": "notes",
    "xl/threadedComments/": "threaded comments",
    "xl/persons/": "persons",
    "xl/richData/": "rich values",
    "xl/metadata.xml": "cell metadata",
    "xl/tables/": "tables",
    "xl/calcChain.xml": "calculation chain",
    "xl/ctrlProps/": "form controls",
    "xl/featurePropertyBag/": "in-cell checkboxes",
    "xl/vbaProject.bin": "VBA project",
}


def raw(path: Path, info: zipfile.ZipInfo) -> bytes:
    """An entry's stored (compressed) bytes, read from its local header."""
    with path.open("rb") as f:
        f.seek(info.header_offset)
        header = f.read(30)
        name_len, extra_len = struct.unpack("<HH", header[26:30])
        f.seek(info.header_offset + 30 + name_len + extra_len)
        return f.read(info.compress_size)


def _edits(path: Path) -> tuple[str, str, dict[tuple[int, int], xlio.CellEdit]]:
    """The first sheet, its part, and the edits: an existing constant, a formula and a text in new
    rows (the text goes to the shared strings)."""
    with xlio.open(path) as wb:
        sheet = wb.sheets[0]
        constant = next(
            (c for c in sheet.cells() if c.formula is None and isinstance(c.value, float)), None
        )
        last = max((c.row for c in sheet.cells()), default=0)
        part = sheet.part
        name = sheet.name
    edits = {(last + 5, 3): xlio.CellEdit("1+1", 2.0), (last + 6, 3): xlio.CellEdit(None, "text")}
    if constant is not None:
        edits[(constant.row, constant.column)] = xlio.CellEdit(None, 42.0)
    return name, part, edits


def _ref(row: int, col: int) -> str:
    letters = ""
    while col:
        col, rest = divmod(col - 1, 26)
        letters = chr(65 + rest) + letters
    return f"{letters}{row}"


def _widened(ref: str, cells: list[tuple[int, int]]) -> str:
    """``ref`` widened to hold ``cells``, as Excel writes a dimension (sheet_extent)."""
    points = []
    for part in ref.split(":"):
        m = re.fullmatch(r"([A-Z]+)(\d+)", part)
        assert m is not None
        col = 0
        for ch in m[1]:
            col = col * 26 + ord(ch) - 64
        points.append((int(m[2]), col))
    points += cells
    rows, cols = [r for r, _ in points], [c for _, c in points]
    first, last = _ref(min(rows), min(cols)), _ref(max(rows), max(cols))
    return first if first == last else f"{first}:{last}"


def _without(xml: str, refs: list[str], rows: list[int]) -> str:
    """The sheet with the edited cells removed, their rows' ``spans`` hints dropped (``patch``
    drops a hint its edit may make wrong; Excel recomputes it), and the rows that held only
    them."""
    for ref in refs:
        xml = re.sub(rf'<(\w+:)?c r="{ref}"[^>]*?(/>|>.*?</(\w+:)?c>)', "", xml, flags=re.S)
        row = re.sub(r"^[A-Z]+", "", ref)
        xml = re.sub(rf'(<(?:\w+:)?row r="{row}"[^>]*?) spans="[^"]*"', r"\1", xml)
    for row in rows:
        xml = re.sub(rf'<(\w+:)?row r="{row}"[^>]*?(/>|>\s*</(\w+:)?row>)', "", xml)
    return xml


@pytest.mark.parametrize("full_calc", [True, False], ids=["full-calc", "no-full-calc"])
@pytest.mark.parametrize("path", WORKBOOKS, ids=lambda p: p.stem)
def test_patch_leaves_every_other_part_as_excel_saved_it(path, full_calc, tmp_path):
    name, sheet_part, edits = _edits(path)
    out = tmp_path / path.name
    changed = xlio.patch(path, out, cells={name: edits}, full_calc_on_load=full_calc)
    assert changed == len(edits)
    with zipfile.ZipFile(path) as a, zipfile.ZipFile(out) as b:
        before, after = a.infolist(), b.infolist()
        names = [i.filename for i in before]
        strings = next((n for n in names if n.endswith("sharedStrings.xml")), None)
        if strings is None:  # the part is made, with its relationship and content type
            assert [i.filename for i in after] == [*names, "xl/sharedStrings.xml"]
            after = after[:-1]
            _check_made_strings(a, b)
        else:
            assert [i.filename for i in after] == names
            _check_strings(a.read(strings), b.read(strings), "text")
        edited = {sheet_part} | ({"xl/workbook.xml"} if full_calc else set())
        edited |= {strings} if strings else {"xl/_rels/workbook.xml.rels", "[Content_Types].xml"}
        for x, y in zip(before, after, strict=True):
            if x.filename in edited:
                continue
            assert (x.compress_type, x.CRC, x.compress_size) == (
                y.compress_type, y.CRC, y.compress_size,
            ), x.filename  # fmt: skip
            assert raw(path, x) == raw(out, y), x.filename
        refs = [_ref(r, c) for r, c in edits]
        new_rows = sorted({r for r, _ in edits})[-2:]
        old_sheet = a.read(sheet_part).decode()
        new_sheet = b.read(sheet_part).decode()
        old_dim = re.search(r'<(?:\w+:)?dimension ref="([^"]*)"/>', old_sheet)
        new_dim = re.search(r'<(?:\w+:)?dimension ref="([^"]*)"/>', new_sheet)
        assert (old_dim is None) == (new_dim is None)
        if old_dim is not None and new_dim is not None:
            assert new_dim[1] == _widened(old_dim[1], list(edits))
            new_sheet = new_sheet.replace(new_dim[0], old_dim[0], 1)
        assert _without(new_sheet, refs, new_rows) == _without(old_sheet, refs, [])
        if full_calc:
            old_book, new_book = a.read("xl/workbook.xml"), b.read("xl/workbook.xml")
            assert new_book.replace(b' fullCalcOnLoad="1"', b"") == old_book
            assert b'fullCalcOnLoad="1"' in new_book


def _check_strings(old: bytes, new: bytes, text: str) -> None:
    """``new`` is ``old`` with one more reference to ``text``, a plain entry reused or appended."""
    head = re.search(rb"<sst\b[^>]*>", old)
    assert head is not None
    count = int(re.search(rb'count="(\d+)"', head[0])[1])  # type: ignore[index]
    unique = int(re.search(rb'uniqueCount="(\d+)"', head[0])[1])  # type: ignore[index]
    held = re.search(rb"<si><t>" + re.escape(text.encode()) + rb"</t></si>", old) is not None
    tag = head[0].replace(b'count="%d"' % count, b'count="%d"' % (count + 1))
    if not held:
        tag = tag.replace(b'uniqueCount="%d"' % unique, b'uniqueCount="%d"' % (unique + 1))
    expected = old.replace(head[0], tag, 1)
    if not held:
        expected = expected.replace(b"</sst>", b"<si><t>" + text.encode() + b"</t></si></sst>")
    assert new == expected


def _check_made_strings(a: zipfile.ZipFile, b: zipfile.ZipFile) -> None:
    """The made part holds the text once; the relationship and content type are added."""
    assert b.read("xl/sharedStrings.xml").endswith(
        b'count="1" uniqueCount="1"><si><t>text</t></si></sst>'
    )
    rels = b.read("xl/_rels/workbook.xml.rels")
    added = re.search(rb'<Relationship Id="rId\d+" Type="[^"]*/sharedStrings" '
                      rb'Target="sharedStrings.xml"/>', rels)  # fmt: skip
    assert added is not None
    assert rels.replace(added[0], b"") == a.read("xl/_rels/workbook.xml.rels")
    override = (b'<Override PartName="/xl/sharedStrings.xml" ContentType="application/vnd.'
                b'openxmlformats-officedocument.spreadsheetml.sharedStrings+xml"/>')  # fmt: skip
    assert b.read("[Content_Types].xml").replace(override, b"") == a.read("[Content_Types].xml")


def test_the_workbooks_cover_every_feature_named():
    names = {n for p in WORKBOOKS for n in zipfile.ZipFile(p).namelist()}
    for prefix, feature in FEATURES.items():
        assert any(n.startswith(prefix) for n in names), feature
    sheets = b"".join(
        zipfile.ZipFile(p).read(n)
        for p in WORKBOOKS
        for n in zipfile.ZipFile(p).namelist()
        if n.startswith("xl/worksheets/sheet")
    )
    for marker in (b"x14:sparklineGroups", b"x14:dataValidations", b"x14:conditionalFormattings",
                   b'<f t="array"', b"<dataValidations"):  # fmt: skip
        assert marker in sheets, marker
