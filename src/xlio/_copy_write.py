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
from dataclasses import dataclass, field

from xlio import _fresh
from xlio._clear import Box, parse_box, ref_of
from xlio._edit import PackageEdit
from xlio._hooks import Stage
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
    XDR,
    A,
    _new_drawing,
    drawing_of,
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
    """The drawings anchored in ``area`` on sheet part ``source``, moved by the offset.

    ``charts`` maps each chart part that goes along to its copy, made already. ``held``, for a
    block moved, is the source's drawing part as it was, whose charts are gone by the time the
    copy is written.
    """

    source: str
    area: Box
    rows: int
    columns: int
    source_sheet: str = ""
    column_width: Size | None = None
    row_height: Size | None = None
    charts: Mapping[str, str] = field(default_factory=dict)
    held: bytes | None = None
    held_rels: Mapping[str, str] = field(default_factory=dict)


_ANCHOR = re.compile(rb"<xdr:(twoCellAnchor|oneCellAnchor|absoluteAnchor)\b[^>]*>.*?</xdr:\1>",
                     re.S)  # fmt: skip
_MARKER = re.compile(rb"(<xdr:(from|to)>\s*<xdr:col>)(\d+)(</xdr:col>\s*<xdr:colOff>-?\d+"
                     rb"</xdr:colOff>\s*<xdr:row>)(\d+)(</xdr:row>)", re.S)  # fmt: skip


def _from_cell(anchor: bytes) -> tuple[int, int] | None:
    m = _MARKER.search(anchor)
    if m is None or m[2] != b"from":
        return None
    return int(m[5]) + 1, int(m[3]) + 1


_EMU = 12_700  # in a point
CHART_TYPE = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
_STYLE = "http://schemas.microsoft.com/office/2011/relationships/chartStyle"
_COLORS = "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle"
_OWN = {_STYLE: ("style", "application/vnd.ms-office.chartstyle+xml"),
        _COLORS: ("colors", "application/vnd.ms-office.chartcolorstyle+xml")}  # fmt: skip
_ONE_CELL = re.compile(rb'<xdr:twoCellAnchor\b[^>]*\beditAs="oneCell"')
_LOCKS = b"<xdr:cNvGraphicFramePr><a:graphicFrameLocks/></xdr:cNvGraphicFramePr>"
_FRAME_ID = re.compile(rb'<c:chart\b[^>]*?\br:id="([^"]*)"')


def _need(size: Size | None, what: str) -> Size:
    if size is None:
        raise ValueError(f"a chart's size is measured here: give {what}")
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


def _covered(anchor: bytes, copy: DrawingCopy) -> Box | None:
    """The cells a chart's anchor covers, or ``None`` for one fixed to the sheet."""
    if anchor.startswith(b"<xdr:absoluteAnchor") or re.match(
            rb'<xdr:twoCellAnchor\b[^>]*\beditAs="absolute"', anchor):  # fmt: skip
        return None
    start = _from_cell(anchor)
    if start is None:
        raise ValueError("a drawing not as Excel writes it")
    if anchor.startswith(b"<xdr:oneCellAnchor"):
        ext = re.search(rb'<xdr:ext cx="(\d+)" cy="(\d+)"/>', anchor)
        offsets = re.search(
            rb"<xdr:colOff>(-?\d+)</xdr:colOff>.*?<xdr:rowOff>(-?\d+)", anchor, re.S
        )
        if ext is None or offsets is None:
            raise ValueError("a drawing not as Excel writes it")
        size = (int(ext[1]) + int(offsets[1]), int(ext[2]) + int(offsets[2]))
        return (*start, *_end(copy, start, size))
    to = re.search(rb"<xdr:to>\s*<xdr:col>(\d+)</xdr:col>\s*<xdr:colOff>(-?\d+)</xdr:colOff>\s*"
                   rb"<xdr:row>(\d+)</xdr:row>\s*<xdr:rowOff>(-?\d+)", anchor)  # fmt: skip
    if to is None:
        raise ValueError("a drawing not as Excel writes it")
    col, col_off, row, row_off = (int(to[k]) for k in range(1, 5))
    return (*start, row + (row_off > 0), col + (col_off > 0))


def charts_going(edit: PackageEdit, copy: DrawingCopy, part: str) -> list[str]:
    """The chart parts that go with the block to sheet ``part``, in the drawing's order.

    A chart goes with a block that reaches to within one cell of each of its edges, unless it is
    fixed to the sheet (capture ``chart_copy_edges``, both platforms).

    Raises:
        ValueError: One of a kind whose copy is not recorded, or a size needed and not given.
    """
    drawing = drawing_of(edit, copy.source)
    if drawing is None:
        return []
    text = edit.read(drawing)
    _check_root(text)
    related = {r: t for r, typ, t, ext in edit.relationships(drawing) if not ext and typ == CHART}
    out = []
    for m in _ANCHOR.finditer(text):
        rid = _FRAME_ID.search(m[0])
        if rid is None or rid[1].decode() not in related:
            continue
        held = _covered(m[0], copy)
        box = copy.area
        if held is None or not (box[0] - 1 <= held[0] and held[2] <= box[2] + 1
                                and box[1] - 1 <= held[1] and held[3] <= box[3] + 1):  # fmt: skip
            continue
        chart = related[rid[1].decode()]
        if b"<xdr:grpSp" in m[0]:
            raise ValueError("a chart in a group of shapes: how Excel copies it is not recorded")
        if re.search(rb"<(?:[\w.-]+:)?pivotSource\b", edit.read(chart)):
            raise ValueError("a pivot chart: how Excel copies it is not recorded")
        moved((held[0], held[1], held[2], held[3]), copy.rows, copy.columns)
        if part == copy.source and _ONE_CELL.match(m[0]):
            _measured(m[0], copy)  # the sizes it needs at the save are given
        out.append(chart)
    return out


def moving(edit: PackageEdit, copy: DrawingCopy) -> tuple[bytes, dict[str, str]]:
    """The source's drawing part as it is and its charts, for a block moved to another sheet.

    Raises:
        ValueError: Anything but a chart anchored in the block: how Excel moves it is not
            recorded.
    """
    drawing = drawing_of(edit, copy.source)
    if drawing is None:
        return b"", {}
    text = edit.read(drawing)
    related = {r: t for r, typ, t, ext in edit.relationships(drawing) if not ext and typ == CHART}
    for m in _ANCHOR.finditer(text):
        rid = _FRAME_ID.search(m[0])
        at = _from_cell(m[0])
        if (rid is None or rid[1].decode() not in related) and (
            at is not None and _inside(copy.area, at)
        ):
            raise ValueError("a picture or shape in a block moved to another sheet: how Excel "
                             "moves it is not recorded")  # fmt: skip
    return text, related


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
    """Copy ``copy``'s drawings to sheet ``part``'s drawing; the sheet's hooks and inserts.

    Raises:
        ValueError: An object related to a part other than an image or a chart among the
            drawings copied, a drawing not as Excel writes it, or one leaving the sheet.
    """
    source = drawing_of(edit, copy.source)
    if source is None and copy.held is None:
        return {}, {}
    if copy.held is not None:
        source_text, source_rels = copy.held, dict(copy.held_rels)
    else:
        assert source is not None
        source_text = edit.read(source)
        source_rels = {r: t for r, typ, t, ext in edit.relationships(source)
                       if not ext and typ in (IMAGE, CHART)}  # fmt: skip
    _check_root(source_text)
    chosen = []
    for m in _ANCHOR.finditer(source_text):
        frame = _FRAME_ID.search(m[0])
        if frame is not None and frame[1].decode() in source_rels:  # a chart: by its whole box
            if source_rels[frame[1].decode()] in copy.charts:
                chosen.append(m)
            continue
        at = _from_cell(m[0])
        if at is None or not _inside(copy.area, at):
            continue
        if b"<xdr:graphicFrame" in m[0] or b"/chart" in m[0]:
            raise ValueError("a slicer, a timeline or a newer chart: how Excel copies it is not "
                             "recorded")  # fmt: skip
        rids = set(re.findall(rb'\br:(?:embed|link|id)="([^"]*)"', m[0]))
        if any(r.decode() not in source_rels for r in rids):
            raise ValueError("a drawing related to a part other than an image")
        chosen.append(m)
    if not chosen:
        return {}, {}
    same = source == drawing_of(edit, part)
    drawing = drawing_of(edit, part)
    rid = None
    if drawing is None:
        drawing = edit.free_name("xl/drawings/drawing{}.xml")
        edit.add(drawing, _new_drawing(), DRAWING_TYPE)
        rid = edit.relate(part, drawing, DRAWING)
    text = edit.read(drawing)
    root = _check_root(text)
    related = {t: r for r, typ, t, ext in edit.relationships(drawing) if typ == IMAGE and not ext}
    next_id = max([int(x) for x in re.findall(rb'<xdr:cNvPr\b[^>]*?\bid="(\d+)"', text)],
                  default=0)  # fmt: skip
    added = b""
    for m in chosen:
        anchor = m[0]
        frame = _FRAME_ID.search(anchor)
        chart = copy.charts.get(source_rels[frame[1].decode()]) if frame is not None else None

        def marker(mm: re.Match[bytes]) -> bytes:
            col, row = int(mm[3]) + copy.columns, int(mm[5]) + copy.rows
            if not (0 <= col < _MAX_COL and 0 <= row < _MAX_ROW):
                raise ValueError("a drawing moved off the sheet")
            return mm[1] + b"%d" % col + mm[4] + b"%d" % row + mm[6]

        anchor = _MARKER.sub(marker, anchor)
        if same and m[1] == b"twoCellAnchor" and b'editAs="oneCell"' in anchor[:60]:
            ext = re.search(rb"<a:ext\s+cx=\"(\d+)\"\s+cy=\"(\d+)\"\s*/>", anchor)
            size = (ext[1], ext[2]) if ext is not None else None
            if chart is not None:  # a frame's own size is 0: its cells' is
                size = _measured(m[0], copy)
            if size is not None:
                anchor = re.sub(rb"^<xdr:twoCellAnchor\b[^>]*>", b"<xdr:oneCellAnchor>", anchor)
                anchor = re.sub(rb"<xdr:to>.*?</xdr:to>",
                                b'<xdr:ext cx="' + size[0] + b'" cy="' + size[1] + b'"/>', anchor,
                                count=1, flags=re.S)  # fmt: skip
                anchor = anchor[: -len(b"</xdr:twoCellAnchor>")] + b"</xdr:oneCellAnchor>"

        def renumber(mm: re.Match[bytes]) -> bytes:
            nonlocal next_id
            next_id = max(next_id, 1) + 1
            element = re.sub(rb'\bid="\d+"', b'id="%d"' % next_id, mm[0], count=1)
            name = re.search(rb'\bname="([^"]*)"', element)
            if name is not None:
                numbered = re.fullmatch(rb"(.*) \d+", name[1])
                if numbered is not None:
                    new = numbered[1] + b" %d" % (next_id - 1)
                    element = element[: name.start(1)] + new + element[name.end(1) :]
            return element

        anchor = re.sub(rb"<xdr:cNvPr\b[^>]*>", renumber, anchor)
        anchor = re.sub(rb'(<a16:creationId\b[^>]*?\bid=")[^"]*(")',
                        lambda mm: mm[1] + _uid().encode() + mm[2], anchor)  # fmt: skip

        if chart is not None:
            own = edit.relate(drawing, chart, CHART).encode()
            anchor = re.sub(rb'(<c:chart\b[^>]*?\br:id=")[^"]*', rb"\g<1>" + own, anchor)
            added += anchor.replace(b"<xdr:cNvGraphicFramePr/>", _LOCKS)
            continue

        def image(mm: re.Match[bytes]) -> bytes:
            target = source_rels[mm[2].decode()]
            if target not in related:
                related[target] = edit.relate(drawing, target, IMAGE)
            return mm[1] + related[target].encode() + mm[3]

        anchor = re.sub(rb'(\br:(?:embed|link|id)=")([^"]*)(")', image, anchor)
        added += anchor
    if root[2]:
        text = text[: root.end() - 2] + b">" + added + b"</" + root[1] + b"wsDr>" + (
            text[root.end() :])  # fmt: skip
    else:
        close = text.rindex(b"</" + root[1] + b"wsDr>")
        text = text[:close] + added + text[close:]
    edit.set(drawing, text)
    if rid is None:
        return {}, {}
    made = rid

    def insert(prefix: bytes) -> bytes:
        return b"<" + prefix + b'drawing r:id="' + made.encode() + b'"/>'

    return {}, {"drawing": (AFTER, insert)}


def _measured(anchor: bytes, copy: DrawingCopy) -> tuple[bytes, bytes]:
    """The size of a two-cell anchor, in EMU, by the sizes of the cells it covers."""
    markers = re.findall(
        rb"<xdr:col>(\d+)</xdr:col>\s*<xdr:colOff>(-?\d+)</xdr:colOff>\s*<xdr:row>(\d+)</xdr:row>"
        rb"\s*<xdr:rowOff>(-?\d+)", anchor)  # fmt: skip
    (col, col_off, row, row_off), (to_col, to_off, to_row, to_row_off) = (
        tuple(int(x) for x in m) for m in markers)  # fmt: skip
    width = sum(_need(copy.column_width, "column_width")(copy.source_sheet, k)
                for k in range(col + 1, to_col + 1))  # fmt: skip
    height = sum(_need(copy.row_height, "row_height")(copy.source_sheet, k)
                 for k in range(row + 1, to_row + 1))  # fmt: skip
    return (b"%d" % round(width * _EMU + to_off - col_off),
            b"%d" % round(height * _EMU + to_row_off - row_off))  # fmt: skip


def _check_root(text: bytes) -> re.Match[bytes]:
    root = re.search(rb"<((?:[\w.-]+:)?)wsDr\b[^>]*?(/?)>", text)
    if root is None or root[1] != b"xdr:":
        raise ValueError("a drawing not as Excel writes it")
    if f'xmlns:xdr="{XDR}"'.encode() not in root[0] or f'xmlns:a="{A}"'.encode() not in root[0]:
        raise ValueError("a drawing naming its namespaces otherwise than Excel")
    return root
