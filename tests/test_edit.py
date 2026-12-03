"""The part-rewrite layer (``xlio._edit``): parts replaced, added and removed, relationships and
content types kept consistent, one atomic save, and every untouched part stored as it was."""

from __future__ import annotations

import io
import shutil
import zipfile
from pathlib import Path

import pytest

import xlio
from tests.test_preserve import raw
from xlio._book import Book
from xlio._edit import CONTENT_TYPES, PackageEdit, at_root_end, rels_part

EXCEL = Path(__file__).parent / "files" / "excel"
DRAWING = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing"
DRAWING_TYPE = "application/vnd.openxmlformats-officedocument.drawing+xml"
EMPTY_DRAWING = (
    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr='
    b'"http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"/>'
)


def _saved(source: Path, out: Path, change) -> dict[str, bytes]:
    with Book(source, None) as book:
        edit = PackageEdit(book.package)
        change(edit, book)
        edit.save(out, source)
    with zipfile.ZipFile(out) as z:
        return {n: z.read(n) for n in z.namelist()}


def _untouched(source: Path, out: Path, changed: set[str]) -> None:
    with zipfile.ZipFile(source) as a, zipfile.ZipFile(out) as b:
        after = {i.filename: i for i in b.infolist()}
        for info in a.infolist():
            if info.filename in changed or info.filename not in after:
                continue
            assert raw(source, info) == raw(out, after[info.filename]), info.filename


def test_a_part_added_with_its_relationship_where_the_source_had_none(tmp_path):
    source = EXCEL / "tables.xlsx"  # its sheet has rels (the tables), and no drawing
    out = tmp_path / "out.xlsx"
    made: dict[str, str] = {}

    def change(edit: PackageEdit, book: Book) -> None:
        sheet = book.sheets[0].part
        name = edit.free_name("xl/drawings/drawing{}.xml")
        edit.add(name, EMPTY_DRAWING, DRAWING_TYPE)
        made["rid"] = edit.relate(sheet, name, DRAWING)
        made.update(sheet=sheet, name=name)

    parts = _saved(source, out, change)
    name, sheet = made["name"], made["sheet"]
    assert name == "xl/drawings/drawing1.xml"
    assert parts[name] == EMPTY_DRAWING
    rels = parts[rels_part(sheet)].decode()
    assert f'Id="{made["rid"]}" Type="{DRAWING}" Target="../drawings/drawing1.xml"' in rels
    assert (
        f'<Override PartName="/{name}" ContentType="{DRAWING_TYPE}"/>'
        in parts[CONTENT_TYPES].decode()
    )
    _untouched(source, out, {CONTENT_TYPES, rels_part(sheet)})
    with xlio.open(out) as wb:
        assert wb.parts.read(name) == EMPTY_DRAWING


def test_a_relationships_part_is_made_when_the_source_has_none(tmp_path):
    source = EXCEL / "conditional.xlsx"  # one sheet, no drawing, no sheet rels
    out = tmp_path / "out.xlsx"
    with Book(source, None) as book:
        sheet = book.sheets[0].part
        assert not PackageEdit(book.package).exists(rels_part(sheet))

    def change(edit: PackageEdit, book: Book) -> None:
        edit.add("xl/drawings/drawing1.xml", EMPTY_DRAWING, DRAWING_TYPE)
        assert edit.relate(sheet, "xl/drawings/drawing1.xml", DRAWING) == "rId1"

    parts = _saved(source, out, change)
    assert b'Target="../drawings/drawing1.xml"' in parts[rels_part(sheet)]
    assert list(parts)[-2:] == ["xl/drawings/drawing1.xml", rels_part(sheet)]
    _untouched(source, out, {CONTENT_TYPES})


def test_removing_a_part_takes_its_relationships_content_type_and_rels(tmp_path):
    source = EXCEL / "notes.xlsx"
    out = tmp_path / "out.xlsx"

    def change(edit: PackageEdit, book: Book) -> None:
        edit.remove("xl/comments1.xml")
        assert not edit.exists("xl/comments1.xml")
        with pytest.raises(KeyError):
            edit.read("xl/comments1.xml")

    parts = _saved(source, out, change)
    assert "xl/comments1.xml" not in parts
    sheet_rels = parts["xl/worksheets/_rels/sheet1.xml.rels"].decode()
    assert "comments1.xml" not in sheet_rels
    assert "../drawings/vmlDrawing1.vml" in sheet_rels  # the other relationship stays
    assert "/xl/comments1.xml" not in parts[CONTENT_TYPES].decode()
    _untouched(source, out, {CONTENT_TYPES, "xl/worksheets/_rels/sheet1.xml.rels"})


def test_a_removed_part_takes_its_own_relationships_part(tmp_path):
    source = EXCEL / "drawings.xlsx"
    out = tmp_path / "out.xlsx"
    parts = _saved(source, out, lambda edit, book: edit.remove("xl/drawings/drawing1.xml"))
    assert "xl/drawings/drawing1.xml" not in parts
    assert "xl/drawings/_rels/drawing1.xml.rels" not in parts
    assert b"drawing1.xml" not in parts["xl/worksheets/_rels/sheet1.xml.rels"]


def test_unknown_content_is_kept_through_a_rewrite():
    data = (
        b'<?xml version="1.0"?>\n<!-- kept --><x:Types xmlns:x="urn:t" xmlns:mc="urn:mc" '
        b'mc:Ignorable="q" q:odd="1" xmlns:q="urn:q"><q:thing a="b"/>  </x:Types>'
    )
    out = at_root_end(data, b"Types", b"<x:Default/>")
    assert out == data.replace(b"  </x:Types>", b"  <x:Default/></x:Types>")
    closed = b'<Types xmlns="urn:t" mc:Ignorable="q"/>'
    assert (
        at_root_end(closed, b"Types", b"<D/>")
        == b'<Types xmlns="urn:t" mc:Ignorable="q"><D/></Types>'
    )


def test_names_and_misuse(tmp_path):
    with Book(EXCEL / "handmade.xlsx", None) as book:
        edit = PackageEdit(book.package)
        # image1.png, image2.png and image3.svg are there
        assert edit.free_name("xl/media/image{}.png") == "xl/media/image3.png"
        with pytest.raises(ValueError, match="already holds"):
            edit.add("xl/styles.xml", b"", None)
        with pytest.raises(KeyError):
            edit.set("xl/nothing.xml", b"")
        edit.ensure_default("png", "image/png")
        assert edit.read(CONTENT_TYPES).count(b'Extension="png"') == 1
        edit.add("xl/new.bin", b"x", "application/octet-stream")
        edit.remove("xl/new.bin")
        assert b"/xl/new.bin" not in edit.read(CONTENT_TYPES)


def test_save_is_atomic_and_may_replace_its_source(tmp_path):
    work = tmp_path / "book.xlsx"
    shutil.copy(EXCEL / "tables.xlsx", work)
    before = work.read_bytes()

    def boom(edit: PackageEdit, book: Book) -> None:
        edit.set("xl/styles.xml", edit.read("xl/styles.xml"))
        raise RuntimeError("stop")

    with pytest.raises(RuntimeError):
        _saved(work, work, boom)
    assert work.read_bytes() == before
    assert [p.name for p in tmp_path.iterdir()] == ["book.xlsx"]
    _saved(work, work, lambda edit, book: edit.set("xl/styles.xml", edit.read("xl/styles.xml")))
    with zipfile.ZipFile(io.BytesIO(work.read_bytes())) as z:
        assert z.testzip() is None
