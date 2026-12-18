"""Tables, notes, threaded comments and drawings copied elsewhere, as Excel pastes them.

Behind ``xlio.edit.Sheet.copy_table``, ``copy_comments`` and ``copy_drawings``. What Excel writes
when it copies a range holding them, alike on both platforms and by both routes (Ctrl+C and
Ctrl+V, and ``Range.Copy`` with a destination; captures ``copies`` and
``tests/captures/windows/copies.tsv``):

- **A table** wholly inside the range: a new part, its ``id`` one past the workbook's highest, a
  new ``xr:uid`` (its ``autoFilter``'s too), ``ref`` and the ``autoFilter`` moved, the columns'
  ids and names kept, each column a new ``xr3:uid``, the calculated column's formula naming the
  new table where it named the old, the style kept; each differential format the table names is
  copied into a new one (the copy's ``dataDxfId`` names the new one). Excel names the copy after
  the source with a number (``Sales`` to ``Sales3``, then ``Sales4``); the name here is the
  caller's.
- **Notes and threaded comments** on the range's cells: each copied to the cell the offset
  gives, in cell order; a note keeps its author and text, with a new revision id; a thread gets
  new ids and keeps its person, time and text, with a new placeholder note (author ``tc={id}``);
  the note's box is the source's, its ``x:Anchor`` moved by the offset.
- **Drawings** whose top-left cell is in the range (a picture partly outside it too): each copied
  with the next ids of the destination's drawing (``cNvPr id``), a name made of its kind and that
  id less one (``Picture 3``), a new ``a16:creationId``, the anchor moved by the offset and the
  ``a:xfrm`` kept as stored; the image is shared, not stored again. On the same sheet a two-cell
  anchor that moves as one cell (``editAs="oneCell"``) becomes a one-cell anchor of the shape's
  size; on another sheet it stays a two-cell anchor.
"""

from __future__ import annotations

import re
from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass, field, replace
from typing import NamedTuple

from xlio import _fresh
from xlio._clear import Box, parse_box, ref_of
from xlio._edit import PackageEdit
from xlio._hooks import Stage
from xlio._markup import Element, applied, fitted, parse
from xlio._notes_write import (
    _COMMENT,
    _THREAD,
    COMMENTS,
    THREAD_REL,
    VML,
    NoteBox,
    NoteStep,
    _add_comment,
    _attr,
    _authors_in_use_order,
    _cell,
    _declare_revision,
    _target,
    note_parts,
    thread_part,
)
from xlio._pictures_write import (
    AFTER,
    CHART,
    DRAWING,
    DRAWING_TYPE,
    IMAGE,
    REL,
    XDR,
    A,
    _new_drawing,
    _remove_with_own,
    drawing_of,
    inserted,
)
from xlio._table_write import TABLE, TABLE_TYPE

__all__ = [
    "CommentCopy",
    "DrawingCopy",
    "TableCopy",
    "copy_comments",
    "copy_drawings",
    "rename_table",
    "table_copy_xml",
]

_MAX_ROW, _MAX_COL = 1_048_576, 16_384
_P = rb"(?:[\w.-]+:)?"
_DXF_ATTRS = (b"dataDxfId", b"headerRowDxfId", b"totalsRowDxfId", b"headerRowBorderDxfId",
              b"tableBorderDxfId", b"totalsRowBorderDxfId")  # fmt: skip
Size = Callable[[str, int], float]
"""A sheet's column width or row height in points, by the sheet's name and the 1-based line."""


def _uid() -> str:
    return _fresh.guid()


def moved(box: Box, rows: int, columns: int) -> Box:
    """``box`` moved by the offset; ``ValueError`` off the grid."""
    r1, c1, r2, c2 = box[0] + rows, box[1] + columns, box[2] + rows, box[3] + columns
    if r1 < 1 or c1 < 1 or r2 > _MAX_ROW or c2 > _MAX_COL:
        raise ValueError(f"{ref_of(box)} moved by ({rows}, {columns}) leaves the sheet")
    return r1, c1, r2, c2


def _moved_ref(ref: bytes, rows: int, columns: int) -> bytes:
    out = []
    for piece in ref.decode().split():
        box = parse_box(piece)
        if box is None:
            raise ValueError(f"a reference xlio cannot move: {piece!r}")
        out.append(ref_of(moved(box, rows, columns)))
    return " ".join(out).encode()


# Tables -----------------------------------------------------------------------------------------


@dataclass(frozen=True)
class TableCopy:
    """A copy of table ``table`` (its part ``source``) named ``name`` at ``(row, column)``."""

    source: str
    table: str
    name: str
    row: int
    column: int
    box: Box


_IDENT = re.compile(r"[\w.\\]")


def rename_table(formula: str, old: str, new: str) -> str:
    """``formula`` with each reference to table ``old`` (by name, case aside) naming ``new``.

    Text in quotes and inside brackets (a column's name) is left as it is; a name followed by
    ``(`` (a function) or ``!`` (a sheet) is not a table's.
    """
    out: list[str] = []
    k, depth, n = 0, 0, len(old)
    while k < len(formula):
        ch = formula[k]
        if ch == '"' and depth == 0:
            end = k + 1
            while end < len(formula):
                if formula[end] == '"':
                    if end + 1 < len(formula) and formula[end + 1] == '"':
                        end += 2
                        continue
                    break
                end += 1
            out.append(formula[k : end + 1])
            k = end + 1
            continue
        if ch == "[":
            depth += 1
        elif ch == "]":
            depth = max(depth - 1, 0)
        elif (
            depth == 0
            and formula[k : k + n].casefold() == old.casefold()
            and (k == 0 or not _IDENT.match(formula[k - 1]))
            and (k + n == len(formula) or not _IDENT.match(formula[k + n]))
            and formula[k + n : k + n + 1] not in ("(", "!")
        ):
            out.append(new)
            k += n
            continue
        out.append(ch)
        k += 1
    return "".join(out)


def _xml_text(data: bytes, old: str, new: str) -> bytes:
    text = data.decode().replace("&lt;", "<").replace("&gt;", ">").replace("&amp;", "&")
    text = rename_table(text, old, new)
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").encode()


_MAIN = b"http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_NAMESPACES = (
    b'xmlns="' + _MAIN + b'" '
    b'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="xr xr3" '
    b'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision" '
    b'xmlns:xr3="http://schemas.microsoft.com/office/spreadsheetml/2016/revision3"'
)
DECLARATION = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'


def _excel_head(head: bytes) -> bytes:
    """The table's root as Excel writes it: its namespaces, and a revision id after ``id``."""
    if not head.startswith(b"<table ") or b'xmlns="' + _MAIN + b'"' not in head:
        raise ValueError("a table part not as Excel writes it")
    rest = re.sub(rb'\s(?:xmlns(?::[\w.-]+)?|mc:Ignorable)="[^"]*"', b"", head[len(b"<table") :])
    if b"xr:uid=" not in rest:
        rest = re.sub(rb'(\sid="\d+")', rb'\1 xr:uid="{}"', rest, count=1)
    return b"<table " + _NAMESPACES + rest


def _with_uid(element: bytes) -> bytes:
    """An ``autoFilter`` or ``tableColumn`` with the revision id Excel gives it."""
    if element.startswith(b"<autoFilter") and b"xr:uid=" not in element:
        end = len(element) - (2 if element.endswith(b"/>") else 1)
        return element[:end] + b' xr:uid="{}"' + element[end:]
    if element.startswith(b"<tableColumn ") and b"xr3:uid=" not in element:
        return re.sub(rb'(\sid="\d+")', rb'\1 xr3:uid="{}"', element, count=1)
    return element


def table_copy_xml(data: bytes, copy: TableCopy, table_id: int, dxf: Callable[[int], int]) -> bytes:
    """The part of ``copy``: ``data`` (the source's part) as Excel writes the copy."""
    root = re.search(rb"<(" + _P + rb")table\b[^>]*>", data)
    if root is None:
        raise ValueError("the table part has no root")
    old = _attr(root[0], b"displayName") or _attr(root[0], b"name") or ""
    source = parse_box(_attr(root[0], b"ref") or "")
    if source is None:
        raise ValueError("the table has no range")
    rows, columns = copy.box[0] - source[0], copy.box[1] - source[1]
    uid = _uid()

    def attrs(element: bytes) -> bytes:
        def one(m: re.Match[bytes]) -> bytes:
            name, value = m[1], m[2]
            if name == b"id" and element is head:
                value = str(table_id).encode()
            elif name in (b"name", b"displayName") and element is head:
                value = copy.name.encode()
            elif name in (b"ref", b"sqref"):
                value = _moved_ref(value, rows, columns)
            elif name == b"xr:uid":
                value = uid.encode()
            elif name == b"xr3:uid":
                value = _uid().encode()
            elif name in _DXF_ATTRS:
                value = str(dxf(int(value))).encode()
            return b" " + name + b'="' + value + b'"'

        return re.sub(rb'\s([\w:.-]+)="([^"]*)"', one, element)

    head = _excel_head(root[0])
    out = DECLARATION + attrs(head)
    rest = data[root.end() :]
    pieces = re.split(rb"(<[^>]*>)", rest)
    formula = False
    for piece in pieces:
        if piece.startswith(b"<") and not piece.startswith((b"</", b"<?", b"<!")):
            out += attrs(_with_uid(piece))
            local = re.match(rb"<(?:[\w.-]+:)?([\w.-]+)", piece)
            formula = bool(local) and local[1] in (b"calculatedColumnFormula",  # type: ignore[index]
                                                   b"totalsRowFormula")  # fmt: skip
            if piece.endswith(b"/>"):
                formula = False
        elif piece.startswith(b"<"):
            out += piece
            formula = False
        elif formula:
            out += _xml_text(piece, old, copy.name)
        else:
            out += piece
    return out


def prepare_tables(
    edit: PackageEdit,
    part: str,
    copies: Sequence[TableCopy],
    taken: set[str],
    ids: list[int],
    boxes: list[Box],
    dxf: Callable[[int], int],
) -> tuple[dict[str, Callable[[bytes, bytes], bytes | None]],
           dict[str, tuple[Sequence[str], Callable[[bytes], bytes]]]]:  # fmt: skip
    """Add ``copies``' parts beside sheet ``part``; the sheet's ``tableParts`` hook and insert.

    Raises:
        ValueError: A copy over a table or a merge (``boxes``), or a name the workbook holds.
    """
    rids = []
    for copy in copies:
        if any(_meets(copy.box, b) for b in boxes):
            raise ValueError(f"{ref_of(copy.box)} overlaps a table or a merge")
        if copy.name.casefold() in taken:
            raise ValueError(f"the workbook holds a name or table {copy.name!r}")
        table_id = max(ids, default=0) + 1
        target = edit.free_name("xl/tables/table{}.xml")
        edit.add(target, table_copy_xml(edit.read(copy.source), copy, table_id, dxf), TABLE_TYPE)
        rids.append(edit.relate(part, target, TABLE))
        taken.add(copy.name.casefold())
        ids.append(table_id)
        boxes.append(copy.box)

    def parts(prefix: bytes) -> bytes:
        return b"".join(b"<" + prefix + b'tablePart r:id="' + r.encode() + b'"/>' for r in rids)

    def hook(element: bytes, prefix: bytes) -> bytes | None:
        inner = re.sub(rb"^<[^>]*?/>$|^<[^>]*>|</(?:[\w.-]+:)?tableParts>$", b"", element)
        inner += parts(prefix)
        n = len(re.findall(rb"<(?:[\w.-]+:)?tablePart\b", inner))
        return (b"<" + prefix + b'tableParts count="%d">' % n + inner
                + b"</" + prefix + b"tableParts>")  # fmt: skip

    def insert(prefix: bytes) -> bytes:
        return hook(b"", prefix) or b""

    return {"tableParts": hook}, {"tableParts": (("extLst",), insert)}


def _meets(a: Box, b: Box) -> bool:
    return a[0] <= b[2] and b[0] <= a[2] and a[1] <= b[3] and b[1] <= a[3]


# Notes and threaded comments ----------------------------------------------------------------------


@dataclass(frozen=True)
class CommentCopy:
    """The notes and threads of ``area`` on sheet part ``source``, moved by the offset."""

    source: str
    area: Box
    rows: int
    columns: int
    source_sheet: str = ""
    sheet: str = ""
    column_width: Size | None = None
    row_height: Size | None = None
    platform: str = "windows"


def _inside(box: Box, at: tuple[int, int]) -> bool:
    return box[0] <= at[0] <= box[2] and box[1] <= at[1] <= box[3]


def _authors(text: bytes) -> list[str]:
    from xlio._notes_write import _AUTHOR, _unesc

    return [_unesc(m[2]) for m in _AUTHOR.finditer(text)]


def _reprefix(element: bytes, old: bytes, new: bytes) -> bytes:
    if old == new:
        return element
    local = rb"[\w.-]+"
    return re.sub(rb"<(/?)" + re.escape(old) + b"(" + local + b")",
                  lambda m: b"<" + m[1] + new + m[2], element)  # fmt: skip


def _shape_for(vml: bytes, at: tuple[int, int]) -> bytes | None:
    for m in re.finditer(rb"<v:shape\b(?:(?!<v:shape\b).)*?</v:shape>", vml, re.S):
        row = re.search(rb"<x:Row>\s*(\d+)", m[0])
        col = re.search(rb"<x:Column>\s*(\d+)", m[0])
        if row and col and (int(row[1]) + 1, int(col[1]) + 1) == at:
            return m[0]
    return None


# A copied note's box, as Excel places it (captures note_copy and copies, both platforms): at the
# default place for its new cell (the next column at 15 units, the row above at 10 units on
# Windows and 5 on the Mac; a note on row 1 at the top row at 2, capture add_parts), the source
# box's size kept; units are pixels on Windows (three quarters of a point) and points on the Mac.
# Excel for Mac gives a thread's placeholder its own size, 104 by 69 points (capture copies).
_UNIT = {"windows": 0.75, "mac": 1.0}
_TOP_OFFSET = {"windows": 10, "mac": 5}
_MAC_PLACEHOLDER = (104.0, 69.0)


def _walk(size: Callable[[int], float], line: int, offset: float, length: float) -> tuple[int, int]:
    """The line and offset ``length`` units past ``offset`` units into ``line`` (0-based)."""
    remaining = length
    while remaining > size(line) - offset:
        remaining -= size(line) - offset
        line, offset = line + 1, 0.0
    return line, round(offset + remaining)


def _number(value: float) -> bytes:
    value = round(value, 6)
    return (repr(value)[:-2] if value.is_integer() else repr(value)).encode()


def _moved_shape(
    shape: bytes, vml: bytes, copy: CommentCopy, at: tuple[int, int], thread: bool
) -> bytes:
    """The source's note box for the copy on ``at`` (row, column), as Excel places it."""
    ids = [int(x) for x in re.findall(rb'<v:shape\b[^>]*?\bid="_x0000_s(\d+)"', vml)]
    if ids:
        n = max(ids) + 1
    else:
        block = re.search(rb'<o:idmap\b[^>]*?\bdata="(\d+)', vml)
        n = 1024 * (int(block[1]) if block else 1) + 1
    z = max([int(x) for x in re.findall(rb"z-index:\s*(-?\d+)", vml)], default=0) + 1
    shape = re.sub(rb'\bid="_x0000_s\d+"', b'id="_x0000_s%d"' % n, shape, count=1)
    shape = re.sub(rb"z-index:\s*-?\d+", b"z-index:%d" % z, shape, count=1)
    platform = copy.platform if copy.platform in _UNIT else "windows"
    unit = _UNIT[platform]
    sizes = {
        m[1]: float(m[2]) * (72.0 if m[3] == b"in" else 1.0)
        for m in re.finditer(rb"\b(width|height):\s*(-?[\d.]+)(pt|in)", shape)
    }
    width, height = sizes.get(b"width", 0.0), sizes.get(b"height", 0.0)
    if thread and platform == "mac":
        width, height = _MAC_PLACEHOLDER
    column_width = copy.column_width or (lambda sheet, k: 48.0)
    row_height = copy.row_height or (lambda sheet, k: 15.0)

    def columns(k: int) -> float:  # 0-based, in units
        return column_width(copy.sheet, k + 1) / unit

    def rows(k: int) -> float:
        return row_height(copy.sheet, k + 1) / unit

    row, column = at
    left = (column, 15)
    top = (row - 2, _TOP_OFFSET[platform]) if row > 1 else (0, 2)
    right = _walk(columns, left[0], left[1], width / unit)
    bottom = _walk(rows, top[0], top[1], height / unit)
    margin_left = sum(column_width(copy.sheet, k) for k in range(1, left[0] + 1)) + left[1] * unit
    margin_top = sum(row_height(copy.sheet, k) for k in range(1, top[0] + 1)) + top[1] * unit
    values = {b"margin-left": margin_left, b"margin-top": margin_top, b"width": width,
              b"height": height}  # fmt: skip
    shape = re.sub(rb"\b(margin-left|margin-top|width|height):\s*(-?[\d.]+)(?:pt|in)",
                   lambda m: m[1] + b":" + _number(values[m[1]]) + b"pt", shape)  # fmt: skip
    anchor = b", ".join(b"%d" % x for x in (*left, *top, *right, *bottom))
    shape = re.sub(rb"(<x:Anchor>\s*)[^<]*?(</x:Anchor>)",
                   lambda m: m[1] + anchor + m[2], shape, flags=re.S)  # fmt: skip
    shape = re.sub(rb"(<x:Row>\s*)\d+", lambda m: m[1] + b"%d" % (row - 1), shape)
    return re.sub(rb"(<x:Column>\s*)\d+", lambda m: m[1] + b"%d" % (column - 1), shape)


def copy_comments(edit: PackageEdit, part: str, copy: CommentCopy) -> Stage:
    """Copy ``copy``'s notes and threads to sheet ``part``; its hooks and inserts.

    Raises:
        ValueError: A copy onto a cell holding a note, or a part not as Excel writes it.
    """
    source_comments = _target(edit, copy.source, COMMENTS)
    if source_comments is None or not edit.exists(source_comments):
        return {}, {}
    source_text = edit.read(source_comments)
    source_vml_part = _target(edit, copy.source, VML)
    source_vml = edit.read(source_vml_part) if source_vml_part and edit.exists(
        source_vml_part) else b""  # fmt: skip
    source_threads_part = _target(edit, copy.source, THREAD_REL)
    source_threads = (edit.read(source_threads_part) if source_threads_part
                      and edit.exists(source_threads_part) else b"")  # fmt: skip
    authors = _authors(source_text)
    src_prefix = (re.search(rb"<(" + _P + rb")comments\b", source_text) or [b"", b""])[1]
    chosen = []
    for m in _COMMENT.finditer(source_text):
        at = _cell(_attr(m[2], b"ref") or "")
        if _inside(copy.area, at):
            chosen.append((at, m))
    if not chosen:
        return {}, {}
    vml, comments, vml_rid = note_parts(edit, part)
    text = _declare_revision(edit.read(comments))
    shapes = edit.read(vml)
    taken = {_cell(_attr(m[2], b"ref") or "") for m in _COMMENT.finditer(text)}
    dst_prefix = (re.search(rb"<(" + _P + rb")comments\b", text) or [b"", b""])[1]
    for at, m in chosen:
        to = (at[0] + copy.rows, at[1] + copy.columns)
        moved((*to, *to), 0, 0)
        if to in taken:
            raise ValueError(f"{ref_of((*to, *to))} has a note already")
        taken.add(to)
        body = re.search(rb"<(" + _P + rb")text\b[^>]*>(.*)</\1text>", m[0], re.S)
        inner = _reprefix(body[2], src_prefix, dst_prefix) if body else b""
        k = int(_attr(m[2], b"authorId") or 0)
        author = authors[k] if k < len(authors) else ""
        step = NoteStep(to[0], to[1], "", author, NoteBox((0, 0, 0, 0, 0, 0, 0, 0), 0, 0, 0, 0))
        uid = None
        if author.startswith("tc=") and source_threads:
            uid = _uid()
            author = f"tc={uid}"
            _copy_thread(edit, part, source_threads, author_id=authors[k][3:], to=to, tid=uid)
        text = _add_comment(text, step, inner.decode(), author, uid)
        shape = _shape_for(source_vml, at)
        if shape is not None:
            new = _moved_shape(shape, shapes, copy, to, uid is not None)
            close = shapes.rindex(b"</xml>")
            shapes = shapes[:close] + new + shapes[close:]
    edit.set(comments, _authors_in_use_order(text))
    edit.set(vml, shapes)
    if vml_rid is None:
        return {}, {}
    rid = vml_rid
    from xlio._notes_write import AFTER as NOTE_AFTER

    def made(prefix: bytes) -> bytes:
        return b"<" + prefix + b'legacyDrawing r:id="' + rid.encode() + b'"/>'

    return {}, {"legacyDrawing": (NOTE_AFTER, made)}


def _copy_thread(edit: PackageEdit, part: str, source: bytes, *, author_id: str,
                 to: tuple[int, int], tid: str) -> None:  # fmt: skip
    """The thread ``author_id`` (``{...}``) of ``source`` copied onto ``to`` with new ids."""
    items = list(_THREAD.finditer(source))
    root = next((m for m in items if _attr(m[2], b"id") == author_id), None)
    if root is None:
        return
    old = author_id
    family = [root] + [m for m in items if _attr(m[2], b"parentId") == old]
    ref = ref_of((*to, *to)).encode()
    out = b""
    for k, m in enumerate(family):
        element = re.sub(rb'\bref="[^"]*"', b'ref="' + ref + b'"', m[0], count=1)
        own = tid if k == 0 else _uid()
        element = re.sub(rb'\bid="[^"]*"', b'id="' + own.encode() + b'"', element, count=1)
        element = re.sub(rb'\bparentId="[^"]*"', b'parentId="' + tid.encode() + b'"', element)
        out += element
    threads = thread_part(edit, part)
    text = edit.read(threads)
    head = re.search(rb"<(" + _P + rb")ThreadedComments\b[^>]*?(/?)>", text)
    if head is None:
        raise ValueError("the threaded comments part has no root")
    src_p = (re.match(rb"<(" + _P + rb")", root[0]) or [b"", b""])[1]
    out = _reprefix(out, src_p, head[1])
    if head[2]:
        text = (text[: head.start()] + head[0][:-2] + b">" + out + b"</" + head[1]
                + b"ThreadedComments>" + text[head.end() :])  # fmt: skip
    else:
        at = None
        for m in _THREAD.finditer(text):
            if _cell(_attr(m[2], b"ref") or "") > to:
                at = m.start()
                break
        if at is None:
            at = text.rindex(b"</" + head[1] + b"ThreadedComments>")
        text = text[:at] + out + text[at:]
    edit.set(threads, text)


# Drawings --------------------------------------------------------------------------------


@dataclass(frozen=True)
class DrawingCopy:
    """The drawings that go with ``area`` of sheet part ``source``, moved by the offset.

    ``anchors`` are theirs as the source's drawing part held them when the copy was asked for, and
    ``related`` its relationships to images and charts; ``charts`` maps each chart part among them
    to its copy, made already. ``cut``: the originals go.
    """

    source: str
    area: Box
    rows: int
    columns: int
    source_sheet: str = ""
    column_width: Size | None = None
    row_height: Size | None = None
    cut: bool = False
    anchors: tuple[Anchor, ...] = ()
    related: Mapping[str, str] = field(default_factory=dict)
    charts: Mapping[str, str] = field(default_factory=dict)


_ANCHORS = ("twoCellAnchor", "oneCellAnchor", "absoluteAnchor")


class Anchor(NamedTuple):
    """A drawing's anchor as its part holds it, and the namespaces it stood in."""

    data: bytes
    scope: Mapping[str, str]

    def read(self) -> Element:
        return parse(self.data, "a drawing", self.scope)


def _anchors(root: Element) -> list[Element]:
    """The drawing's anchors, one in another aside."""
    out, waiting = [], [root]
    while waiting:
        element = waiting.pop()
        if element.uri == XDR and element.name in _ANCHORS:
            out.append(element)
        else:
            waiting.extend(reversed(element.children))
    return out


def _marker(anchor: Element, name: str) -> dict[str, Element] | None:
    """The marker ``from`` or ``to`` of an anchor: its ``col``, ``colOff``, ``row``, ``rowOff``."""
    marker = anchor.child(name)
    if marker is None:
        return None
    out = {}
    for child in ("col", "colOff", "row", "rowOff"):
        held = marker.child(child)
        try:
            if held is None:
                raise ValueError
            held.number()
        except ValueError:
            raise ValueError(f"a drawing whose {name} has no {child}") from None
        out[child] = held
    return out


def _places(anchor: Element, name: str) -> tuple[int, int, int, int]:
    """A marker's column, its offset, its row and its offset."""
    marker = _marker(anchor, name)
    if marker is None:
        raise ValueError(f"a drawing without its {name}")
    return tuple(marker[k].number() for k in ("col", "colOff", "row", "rowOff"))  # type: ignore[return-value]


def _from_cell(anchor: Element) -> tuple[int, int] | None:
    if anchor.name == "absoluteAnchor":
        return None
    col, _, row, _ = _places(anchor, "from")
    return row + 1, col + 1


def _extent(element: Element | None) -> tuple[int, int] | None:
    """An ``ext``'s size in EMU."""
    if element is None:
        return None
    cx, cy = element.value("cx"), element.value("cy")
    return (int(cx), int(cy)) if cx is not None and cy is not None else None


def _moves_only(anchor: Element) -> bool:
    """A two-cell anchor that moves with its cells and keeps its size."""
    return anchor.name == "twoCellAnchor" and anchor.value("editAs") == b"oneCell"


def _frame_chart(anchor: Element) -> tuple[Element, str] | None:
    """The element naming the anchor's chart (``c:chart``), and its relationship's id."""
    for e in anchor.find(_CHART_NS, "chart"):
        rid = e.value("id", REL)
        if rid is not None:
            return e, rid.decode()
    return None


_EMU = 12_700  # in a point
CHART_TYPE = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
_STYLE = "http://schemas.microsoft.com/office/2011/relationships/chartStyle"
_COLORS = "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle"
_OWN = {_STYLE: ("style", "application/vnd.ms-office.chartstyle+xml"),
        _COLORS: ("colors", "application/vnd.ms-office.chartcolorstyle+xml")}  # fmt: skip
_CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
_CREATION = "http://schemas.microsoft.com/office/drawing/2014/main"


def _need(size: Size | None, what: str) -> Size:
    if size is None:
        raise ValueError(f"a drawing's size is measured here: give {what}")
    return size


def _end(copy: DrawingCopy, start: tuple[int, int], ext: tuple[int, int]) -> tuple[int, int]:
    """The last cell (row, column) an object of size ``ext`` from a cell's corner covers."""
    sizes = (_need(copy.row_height, "row_height"), _need(copy.column_width, "column_width"))
    out = []
    for size, first, length in zip(sizes, start, (ext[1], ext[0]), strict=True):
        left, at = length / _EMU, first
        while (left := left - size(copy.source_sheet, at)) > 1e-6 and at < _MAX_ROW:
            at += 1
        out.append(at)
    return out[0], out[1]


def _covered(anchor: Element, copy: DrawingCopy) -> Box | None:
    """The cells a drawing's anchor covers, or ``None`` for one fixed to the sheet."""
    if anchor.name == "absoluteAnchor" or (
        anchor.name == "twoCellAnchor" and anchor.value("editAs") == b"absolute"
    ):
        return None
    col, col_off, row, row_off = _places(anchor, "from")
    start = row + 1, col + 1
    if anchor.name == "oneCellAnchor":
        ext = _extent(anchor.child("ext"))
        if ext is None:
            raise ValueError("a drawing on one cell without its size")
        return (*start, *_end(copy, start, (ext[0] + col_off, ext[1] + row_off)))
    col, col_off, row, row_off = _places(anchor, "to")
    return (*start, row + (row_off > 0), col + (col_off > 0))


def going(edit: PackageEdit, copy: DrawingCopy, part: str) -> DrawingCopy:
    """``copy`` with the drawings that go with its block to sheet ``part``.

    A picture, shape, group or chart goes with a block that reaches to within one cell of each of
    its edges, unless it is fixed to the sheet (captures ``drawing_move`` and
    ``chart_copy_edges``, both platforms).

    Raises:
        ValueError: One of a kind whose copy is not recorded, or a size needed and not given.
    """
    drawing = drawing_of(edit, copy.source)
    if drawing is None:
        return copy
    related = {r: t for r, typ, t, ext in edit.relationships(drawing)
               if not ext and typ in (IMAGE, CHART)}  # fmt: skip
    out, box = [], copy.area
    for anchor in _anchors(parse(edit.read(drawing), drawing)):
        start = _from_cell(anchor)
        if start is not None and not _inside(
            (box[0] - 1, box[1] - 1, box[2] + 1, box[3] + 1), start
        ):
            continue  # its size aside, which may not be given
        held = _covered(anchor, copy)
        if held is None or held[2] > box[2] + 1 or held[3] > box[3] + 1:
            continue
        frame = _frame_chart(anchor)
        chart = related.get(frame[1]) if frame is not None else None
        if chart is None:
            if any((e.uri == XDR and e.name == "graphicFrame") or "/chart" in e.uri
                   for e in anchor.walk()):  # fmt: skip
                raise ValueError("a slicer, a timeline or a newer chart: how Excel copies it is "
                                 "not recorded")  # fmt: skip
            if any(rid.decode() not in related for _, _, rid in _ids(anchor)):
                raise ValueError("a drawing related to a part other than an image")
        elif next(anchor.find(XDR, "grpSp"), None) is not None:
            raise ValueError("a chart in a group of shapes: how Excel copies it is not recorded")
        elif re.search(rb"<(?:[\w.-]+:)?pivotSource\b", edit.read(chart)):
            raise ValueError("a pivot chart: how Excel copies it is not recorded")
        moved((held[0], held[1], held[2], held[3]), copy.rows, copy.columns)
        if (copy.cut or part == copy.source) and _moves_only(anchor):
            _size(anchor, copy, chart is not None)  # what it needs at the save is given
        out.append(Anchor(anchor.data[anchor.start : anchor.end], anchor.scope))
    return replace(copy, anchors=tuple(out), related=related)


def _ids(anchor: Element) -> list[tuple[int, int, bytes]]:
    """Each relationship an anchor names (``r:embed``, ``r:link``, ``r:id``): its place and id."""
    return [
        (start, end, e.data[start:end])
        for e in anchor.walk()
        for prefix, name, start, end in e.attributes()
        if name in ("embed", "link", "id") and prefix and e.scope.get(prefix) == REL
    ]


def chart_parts(copy: DrawingCopy) -> list[str]:
    """The chart parts among the drawings that go, in their order."""
    found = (_frame_chart(a.read()) for a in copy.anchors)
    return [copy.related[f[1]] for f in found if f is not None]


def remove_moved(edit: PackageEdit, part: str, copy: DrawingCopy) -> Stage:
    """Take the drawings of a block cut off its sheet ``part``, the charts with their parts.

    The drawing part goes too once nothing is left in it.
    """
    drawing = drawing_of(edit, part)
    if drawing is None:
        return {}, {}
    text = edit.read(drawing)
    for anchor in copy.anchors:
        if anchor.data not in text:
            raise ValueError("a drawing of the block cut was changed in the same edit")
        text = text.replace(anchor.data, b"", 1)
    for chart in chart_parts(copy):
        _remove_with_own(edit, chart)
    if _anchors(parse(text, drawing)):
        edit.set(drawing, text)
        return {}, {}
    edit.remove(drawing)
    return {"drawing": lambda _, __: b""}, {}


def copy_chart(edit: PackageEdit, part: str) -> str:
    """A copy of a chart part, its style and colors parts copied with it; its name.

    As Excel copies it (captures ``chart_copy_edges`` and, of xlcraft's, ``chart_copy``): byte for
    byte but for its series' ids (``c16:uniqueId``), which get one new random tail.

    Raises:
        ValueError: A chart related to another part (shapes drawn in it, an embedded workbook).
    """
    own = edit.relationships(part)
    for _, kind, _, external in own:
        if external or kind not in (_STYLE, _COLORS):
            raise ValueError(f"{part}: a chart related to a part other than its style and "
                             "colors: how Excel copies it is not recorded")  # fmt: skip
    made = edit.free_name("xl/charts/chart{}.xml")
    number = made.removeprefix("xl/charts/chart").removesuffix(".xml")
    tail = _uid().encode()[9:]
    data = re.sub(rb'(<c16:uniqueId val="\{[0-9A-Fa-f]{8})-[^"]*(")',
                  lambda m: m[1] + tail + m[2], edit.read(part))  # fmt: skip
    edit.add(made, data, CHART_TYPE)
    for _, kind, target, _ in own:
        stem, content_type = _OWN[kind]
        name = f"xl/charts/{stem}{number}.xml"
        name = name if not edit.exists(name) else edit.free_name(f"xl/charts/{stem}{{}}.xml")
        edit.add(name, edit.read(target), content_type)
        edit.relate(made, name, kind)
    return made


def copy_drawings(edit: PackageEdit, part: str, copy: DrawingCopy) -> Stage:
    """Write ``copy``'s drawings into sheet ``part``'s drawing; the sheet's hooks and inserts.

    Raises:
        ValueError: A drawing not as Excel writes it, or one leaving the sheet.
    """
    if not copy.anchors:
        return {}, {}
    source_rels = copy.related
    # on its own sheet, and wherever a block is cut to, what moves without sizing with its cells
    # is anchored to one cell
    single = copy.cut or copy.source == part
    drawing = drawing_of(edit, part)
    rid = None
    if drawing is None:
        drawing = edit.free_name("xl/drawings/drawing{}.xml")
        edit.add(drawing, _new_drawing(), DRAWING_TYPE)
        rid = edit.relate(part, drawing, DRAWING)
    text = edit.read(drawing)
    root = parse(text, drawing)
    related = {t: r for r, typ, t, ext in edit.relationships(drawing) if typ == IMAGE and not ext}
    ids = [int(i) for e in root.find(XDR, "cNvPr")
           if (i := e.value("id")) is not None and i.isdigit()]  # fmt: skip
    next_id = max(ids, default=0)
    added = b""
    for held in copy.anchors:
        anchor = held.read()
        frame = _frame_chart(anchor)
        chart = copy.charts.get(source_rels[frame[1]]) if frame is not None else None
        changes: list[tuple[int, int, bytes]] = []
        size = (_size(anchor, copy, chart is not None)
                if single and _moves_only(anchor) else None)  # fmt: skip
        for name in ("from",) if size is not None else ("from", "to"):
            marker = _marker(anchor, name)
            if marker is None:
                continue
            col, row = marker["col"], marker["row"]
            to_col, to_row = col.number() + copy.columns, row.number() + copy.rows
            if not (0 <= to_col < _MAX_COL and 0 <= to_row < _MAX_ROW):
                raise ValueError("a drawing moved off the sheet")
            changes += [
                (col.head, col.close, b"%d" % to_col),
                (row.head, row.close, b"%d" % to_row),
            ]
        if size is not None:  # its edit as one cell goes, what its tag declares stays
            one, to = anchor.tag("oneCellAnchor"), anchor.child("to")
            assert to is not None
            said = b"".join(
                b' %s="%s"' % (f"{p}:{n}".encode() if p else n.encode(), anchor.data[i:j])
                for p, n, i, j in anchor.attributes() if "xmlns" in (p, n)
            )  # fmt: skip
            changes += [
                (anchor.start, anchor.head, b"<" + one + said + b">"),
                (to.start, to.end, b'<%s cx="%d" cy="%d"/>' % (to.tag("ext"), *size)),
                (anchor.close, anchor.end, b"</" + one + b">"),
            ]
        for e in anchor.find(XDR, "cNvPr"):
            next_id = max(next_id, 1) + 1
            at = e.attribute("id")
            if at is not None:
                changes.append((*at, b"%d" % next_id))
            at = e.attribute("name")
            if at is not None:
                numbered = re.fullmatch(rb"(.*) \d+", e.data[at[0] : at[1]])
                if numbered is not None:
                    changes.append((*at, numbered[1] + b" %d" % (next_id - 1)))
        for e in anchor.find(_CREATION, "creationId"):
            at = e.attribute("id")
            if at is not None:
                changes.append((*at, _uid().encode()))
        if chart is not None and frame is not None:
            at = frame[0].attribute("id", REL)
            assert at is not None
            changes.append((*at, edit.relate(drawing, chart, CHART).encode()))
            for e in anchor.find(XDR, "cNvGraphicFramePr"):
                if not e.children:  # as Excel writes a copy's
                    changes.append((e.start, e.end, _locks(e)))
        else:
            for start, end, rid_held in _ids(anchor):
                target = source_rels[rid_held.decode()]
                if target not in related:
                    related[target] = edit.relate(drawing, target, IMAGE)
                changes.append((start, end, related[target].encode()))
        added += fitted(applied(anchor.data, changes), drawing, held.scope, root.scope)
    text = inserted(text, root, added)
    edit.set(drawing, text)
    if rid is None:
        return {}, {}
    made = rid

    def insert(prefix: bytes) -> bytes:
        return b"<" + prefix + b'drawing r:id="' + made.encode() + b'"/>'

    return {}, {"drawing": (AFTER, insert)}


def _locks(frame: Element) -> bytes:
    """An empty ``cNvGraphicFramePr`` with the ``a:graphicFrameLocks`` Excel writes in a copy."""
    tag = frame.tag(frame.name)
    prefix = next((p for p, uri in frame.scope.items() if uri == A and p), None)
    locks = f"<{prefix}:graphicFrameLocks/>" if prefix else f'<graphicFrameLocks xmlns="{A}"/>'
    return b"<%s>%s</%s>" % (tag, locks.encode(), tag)


def _size(anchor: Element, copy: DrawingCopy, chart: bool) -> tuple[int, int] | None:
    """A two-cell anchor's size: its cells', or without their sizes a shape's own (``a:ext``)."""
    if chart or (copy.column_width is not None and copy.row_height is not None):
        return _measured(anchor, copy)  # a chart's frame has no size of its own
    return next((size for e in anchor.find(A, "ext") if (size := _extent(e)) is not None), None)


def _measured(anchor: Element, copy: DrawingCopy) -> tuple[int, int]:
    """The size of a two-cell anchor, in EMU, by the sizes of the cells it covers."""
    col, col_off, row, row_off = _places(anchor, "from")
    to_col, to_off, to_row, to_row_off = _places(anchor, "to")
    width = sum(_need(copy.column_width, "column_width")(copy.source_sheet, k)
                for k in range(col + 1, to_col + 1))  # fmt: skip
    height = sum(_need(copy.row_height, "row_height")(copy.source_sheet, k)
                 for k in range(row + 1, to_row + 1))  # fmt: skip
    return round(width * _EMU + to_off - col_off), round(height * _EMU + to_row_off - row_off)
