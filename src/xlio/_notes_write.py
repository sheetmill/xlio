"""Notes and threaded comments added to a sheet, as Excel writes them.

What Excel writes for a note its scripting adds (``AddComment``) and for a threaded comment
(capture ``add_parts``, notes on both platforms, threads on Windows):

- the comments part (``xl/commentsN.xml``, made with Excel's root where the sheet has none, and
  its root declaring the revision namespace where it does not): the authors listed once each, in
  the order of their first comment; the comment in cell order, with ``shapeId="0"``, a random
  revision id where the part declares the namespace, and its text as one bold run in the
  platform's note font (Windows: Tahoma 9, ``color indexed="81"``, ``charset 1``; Mac: Tahoma 10,
  ``color rgb="FF000000"``, ``family 2``);
- the VML part (``xl/drawings/vmlDrawingN.vml``, made where the sheet has none, with the note
  shape type once): a hidden note box after the others, its id one past the part's highest and
  its ``z-index`` the next, in the platform's fill (Windows ``infoBackground``, Mac
  ``#ffffe1``); the box's place (``x:Anchor``) and its position and size in points (the ``style``)
  are the caller's, measured from the sheet's columns and rows;
- the sheet's ``<legacyDrawing>``, relationships and content types where it has none;
- for a threaded comment, its part (``xl/threadedComments/threadedCommentN.xml``) in cell order
  (``ref``, ``dT`` in UTC to hundredths, ``personId``, ``id``), the workbook's persons part with
  the author (``displayName`` and ``userId`` the name, ``providerId="None"``, a random ``id``,
  reused by name), and a placeholder note whose author is ``tc={id}``, whose revision id is the
  thread's and whose text is Excel's notice.

Replies are written as Excel's Reply writes them (capture ``reply_add``, Windows): each a
``threadedComment`` with the thread's ``parentId`` after the thread's last reply, and in the
placeholder's text a ``Reply:`` line. Not captured, and done as stated: the order of comments on
different rows and columns (row by row); the VML block number of a part made beside another
sheet's (one past the workbook's highest).
"""

from __future__ import annotations

import datetime
import re
import uuid
from collections.abc import Callable, Sequence
from dataclasses import dataclass

from xlio._cells import unescape
from xlio._clear import ref_of
from xlio._edit import PackageEdit
from xlio._write import text_escape

__all__ = ["NoteBox", "NoteStep", "prepare"]

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
REVISION = "http://schemas.microsoft.com/office/spreadsheetml/2014/revision"
THREADS_NS = "http://schemas.microsoft.com/office/spreadsheetml/2018/threadedcomments"
REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/"
COMMENTS = REL + "comments"
VML = REL + "vmlDrawing"
THREAD_REL = "http://schemas.microsoft.com/office/2017/10/relationships/threadedComment"
PERSON_REL = "http://schemas.microsoft.com/office/2017/10/relationships/person"
COMMENTS_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml.comments+xml"
VML_TYPE = "application/vnd.openxmlformats-officedocument.vmlDrawing"
THREAD_TYPE = "application/vnd.ms-excel.threadedcomments+xml"
PERSON_TYPE = "application/vnd.ms-excel.person+xml"
DECLARATION = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
FONT = {
    "windows": '<b/><sz val="9"/><color indexed="81"/><rFont val="Tahoma"/><charset val="1"/>',
    "mac": '<b/><sz val="10"/><color rgb="FF000000"/><rFont val="Tahoma"/><family val="2"/>',
}
FILL = {"windows": "infoBackground [80]", "mac": "#ffffe1 [80]"}
NOTICE = (
    "[Threaded comment]\r\n\r\nYour version of Excel allows you to read this threaded comment; "
    "however, any edits to it will get removed if the file is opened in a newer version of Excel. "
    "Learn more: https://go.microsoft.com/fwlink/?linkid=870924\r\n\r\nComment:\r\n    "
)
# The worksheet's children after legacyDrawing (ECMA-376 Part 1, 18.3.1.99).
AFTER = ("legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls", "webPublishItems",
         "tableParts", "extLst")  # fmt: skip
_P = rb"(?:[\w.-]+:)?"
_COMMENT = re.compile(rb"<(" + _P + rb")comment\b([^>]*?)(?:/>|>.*?</\1comment>)", re.S)
_AUTHOR = re.compile(rb"<(" + _P + rb")author>(.*?)</\1author>", re.S)
_THREAD = re.compile(
    rb"<(" + _P + rb")threadedComment\b([^>]*?)(?:/>|>.*?</\1threadedComment>)", re.S
)  # fmt: skip
_PERSON = re.compile(rb"<(" + _P + rb")person\b([^>]*?)/?>", re.S)


@dataclass(frozen=True)
class NoteBox:
    """Where a note's box is drawn, as the caller measures it from the sheet's columns and rows.

    Excel writes both forms of the place in the note's VML shape: ``x:Anchor`` and the shape's
    ``style``. xlio computes neither: they depend on the columns' widths and the rows' heights in
    pixels on the edit's platform (Windows: A1's note at ``(1, 15, 0, 2, 3, 31, 4, 1)``, 59.25,
    1.5, 108, 59.25 on a sheet of default sizes; Mac: ``(1, 15, 0, 2, 3, 13, 4, 11)``, 68, 2, 104,
    69; captures ``add_parts`` and ``note_anchor``).

    Attributes:
        anchor: The 8 numbers of ``x:Anchor``: the left column and its offset, the top row and its
            offset, the right column and its offset, the bottom row and its offset; columns and
            rows 0-based, offsets in pixels.
        left: The box's left edge, in points from the sheet's left.
        top: The box's top edge, in points from the sheet's top.
        width: The box's width, in points.
        height: The box's height, in points.
    """

    anchor: tuple[int, int, int, int, int, int, int, int]
    left: float
    top: float
    width: float
    height: float

    def __post_init__(self) -> None:
        import math

        if len(self.anchor) != 8 or any(type(x) is not int or x < 0 for x in self.anchor):
            raise ValueError("a note's anchor is 8 whole numbers, none negative")
        sizes = (self.left, self.top, self.width, self.height)
        if any(not math.isfinite(x) or x < 0 for x in sizes):
            raise ValueError("a note box's position and size are finite and not negative")


@dataclass(frozen=True)
class NoteStep:
    """A note on ``(row, column)``, 1-based; with ``thread``, a threaded comment's placeholder.

    ``thread``: the replies (author, text) after the comment, and when it was made.
    """

    row: int
    column: int
    text: str
    author: str
    box: NoteBox
    thread: tuple[tuple[tuple[str, str], ...], datetime.datetime | None] | None = None


def _esc(text: str) -> str:
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _attr_esc(text: str) -> str:
    return _esc(text).replace('"', "&quot;")


def _unesc(text: bytes) -> str:
    s = text.decode()
    s = re.sub(r"&#x([0-9A-Fa-f]+);", lambda m: chr(int(m[1], 16)), s)
    s = re.sub(r"&#(\d+);", lambda m: chr(int(m[1])), s)
    return unescape(s.replace("&lt;", "<").replace("&gt;", ">").replace("&quot;", '"').replace(
        "&apos;", "'").replace("&amp;", "&"))  # fmt: skip


def _uid() -> str:
    return "{" + str(uuid.uuid4()).upper() + "}"


def _number(value: float) -> str:
    return str(int(value)) if value == int(value) else repr(value)


def _attr(attrs: bytes, name: bytes) -> str | None:
    m = re.search(rb"\b" + name + rb'="([^"]*)"', attrs)
    return m[1].decode() if m else None


def _cell(ref: str) -> tuple[int, int]:
    m = re.fullmatch(r"\$?([A-Z]{1,3})\$?(\d+)", ref.upper())
    if m is None:
        return (0, 0)
    col = 0
    for ch in m[1]:
        col = col * 26 + ord(ch) - 64
    return int(m[2]), col


def _t(text: str) -> str:
    space = ' xml:space="preserve"' if text != text.strip() else ""
    return f"<t{space}>{text_escape(text)}</t>"


def _when(moment: datetime.datetime | None) -> str:
    """``dT`` as Excel writes it: UTC, to hundredths of a second."""
    at = moment or datetime.datetime.now(datetime.UTC)
    if at.tzinfo is not None:
        at = at.astimezone(datetime.UTC).replace(tzinfo=None)
    return at.strftime("%Y-%m-%dT%H:%M:%S.") + f"{at.microsecond // 10000:02d}"


# The comments part ------------------------------------------------------------------------------


def _new_comments() -> bytes:
    return (
        f'{DECLARATION}<comments xmlns="{MAIN}" '
        'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" '
        f'mc:Ignorable="xr" xmlns:xr="{REVISION}"><authors></authors><commentList></commentList>'
        "</comments>"
    ).encode()


def _author_index(text: bytes, name: str) -> tuple[bytes, int]:
    """``text`` with ``name`` listed among the authors (appended if new), and its index."""
    authors = list(_AUTHOR.finditer(text))
    for k, m in enumerate(authors):
        if _unesc(m[2]) == name:
            return text, k
    if authors:
        p = authors[-1][1]
        at = authors[-1].end()
    else:
        block = re.search(rb"<(" + _P + rb")authors\b[^>]*?(/?)>", text)
        if block is None:
            raise ValueError("the comments part has no list of authors")
        p = block[1]
        if block[2]:  # <authors/>
            text = text[: block.start()] + b"<" + p + b"authors></" + p + b"authors>" + (
                text[block.end() :])  # fmt: skip
            block = re.search(rb"<" + re.escape(p) + rb"authors\b[^>]*>", text)
            assert block is not None
        at = block.end()
    element = b"<" + p + b"author>" + text_escape(name).encode() + b"</" + p + b"author>"
    return text[:at] + element + text[at:], len(authors)


def _add_comment(text: bytes, step: NoteStep, body: str, author: str, uid: str | None) -> bytes:
    text, index = _author_index(text, author)
    root = re.search(rb"<(" + _P + rb")comments\b[^>]*>", text)
    assert root is not None
    p = root[1].decode()
    declares = f'xmlns:xr="{REVISION}"'.encode() in root[0]
    ref = ref_of((step.row, step.column, step.row, step.column))
    rid = uid if uid is not None else (_uid() if declares else None)
    attrs = f' ref="{ref}" authorId="{index}" shapeId="0"' + (f' xr:uid="{rid}"' if rid else "")
    element = f"<{p}comment{attrs}><{p}text>{body}</{p}text></{p}comment>".encode()
    for m in _COMMENT.finditer(text):
        if _cell(_attr(m[2], b"ref") or "") > (step.row, step.column):
            return text[: m.start()] + element + text[m.start() :]
    block = re.search(rb"<(" + _P + rb")commentList\b[^>]*?(/?)>", text)
    if block is None:
        raise ValueError("the comments part has no comment list")
    if block[2]:
        q = block[1]
        return text[: block.start()] + b"<" + q + b"commentList>" + element + (
            b"</" + q + b"commentList>") + text[block.end() :]  # fmt: skip
    close = text.rindex(b"</" + block[1] + b"commentList>")
    return text[:close] + element + text[close:]


def _declare_revision(text: bytes) -> bytes:
    """The comments part with its root declaring the revision namespace, as Excel's does."""
    root = re.search(rb"<(" + _P + rb")comments\b[^>]*>", text)
    assert root is not None
    head = root[0]
    if f'xmlns:xr="{REVISION}"'.encode() in head:
        return text
    mc = b"http://schemas.openxmlformats.org/markup-compatibility/2006"
    add = b""
    prefix = re.search(rb'xmlns:([\w.-]+)="' + re.escape(mc) + rb'"', head)
    if prefix is None:
        add += b' xmlns:mc="' + mc + b'"'
        name = b"mc"
    else:
        name = prefix[1]
    ignorable = re.search(rb"\b" + re.escape(name) + rb':Ignorable="([^"]*)"', head)
    if ignorable is None:
        add += b" " + name + b':Ignorable="xr"'
    else:
        head = head[: ignorable.end(1)] + b" xr" + head[ignorable.end(1) :]
    add += f' xmlns:xr="{REVISION}"'.encode()
    end = len(head) - (2 if head.endswith(b"/>") else 1)
    head = head[:end] + add + head[end:]
    return text[: root.start()] + head + text[root.end() :]


def _authors_in_use_order(text: bytes) -> bytes:
    """Authors listed in the order of their first comment, renumbered, as Excel saves them."""
    authors = list(_AUTHOR.finditer(text))
    order: list[int] = []
    for m in _COMMENT.finditer(text):
        k = int(_attr(m[2], b"authorId") or 0)
        if k < len(authors) and k not in order:
            order.append(k)
    order += [k for k in range(len(authors)) if k not in order]
    if order == list(range(len(authors))):
        return text
    renumber = {old: new for new, old in enumerate(order)}
    listed = b"".join(authors[k][0] for k in order)
    text = text[: authors[0].start()] + listed + text[authors[-1].end() :]
    return _COMMENT.sub(
        lambda m: re.sub(rb'\bauthorId="(\d+)"',
                         lambda a: b'authorId="%d"' % renumber.get(int(a[1]), int(a[1])),
                         m[0], count=1),
        text,
    )  # fmt: skip


# The VML part ---------------------------------------------------------------------------------


def _shape_type() -> str:
    return ('<v:shapetype id="_x0000_t202" coordsize="21600,21600" o:spt="202"\r\n'
            '  path="m,l,21600r21600,l21600,xe">\r\n  <v:stroke joinstyle="miter"/>\r\n'
            '  <v:path gradientshapeok="t" o:connecttype="rect"/>\r\n </v:shapetype>')  # fmt: skip


def _new_vml(block: int) -> bytes:
    return (
        '<xml xmlns:v="urn:schemas-microsoft-com:vml"\r\n'
        ' xmlns:o="urn:schemas-microsoft-com:office:office"\r\n'
        ' xmlns:x="urn:schemas-microsoft-com:office:excel">\r\n'
        ' <o:shapelayout v:ext="edit">\r\n'
        f'  <o:idmap v:ext="edit" data="{block}"/>\r\n'
        " </o:shapelayout>" + _shape_type() + "</xml>"
    ).encode()


def _shape(n: int, z: int, step: NoteStep, platform: str) -> str:
    b = step.box
    fill = FILL[platform]
    anchor = ", ".join(str(x) for x in b.anchor)
    return (
        f'<v:shape id="_x0000_s{n}" type="#_x0000_t202" style=\'position:absolute;\r\n'
        f"  margin-left:{_number(b.left)}pt;margin-top:{_number(b.top)}pt;"
        f"width:{_number(b.width)}pt;height:{_number(b.height)}pt;z-index:{z};\r\n"
        f'  visibility:hidden\' fillcolor="{fill}" strokecolor="none [81]"\r\n'
        '  o:insetmode="auto">\r\n'
        f'  <v:fill color2="{fill}"/>\r\n'
        '  <v:shadow color="none [81]" obscured="t"/>\r\n'
        '  <v:path o:connecttype="none"/>\r\n'
        "  <v:textbox style='mso-direction-alt:auto'>\r\n"
        "   <div style='text-align:left'></div>\r\n"
        "  </v:textbox>\r\n"
        '  <x:ClientData ObjectType="Note">\r\n'
        "   <x:MoveWithCells/>\r\n"
        "   <x:SizeWithCells/>\r\n"
        "   <x:Anchor>\r\n"
        f"    {anchor}</x:Anchor>\r\n"
        "   <x:AutoFill>False</x:AutoFill>\r\n"
        f"   <x:Row>{step.row - 1}</x:Row>\r\n"
        f"   <x:Column>{step.column - 1}</x:Column>\r\n"
        "  </x:ClientData>\r\n"
        " </v:shape>"
    )


def _add_shape(text: bytes, step: NoteStep, platform: str) -> bytes:
    ids = [int(x) for x in re.findall(rb'<v:shape\b[^>]*?\bid="_x0000_s(\d+)"', text)]
    if ids:
        n = max(ids) + 1
    else:
        block = re.search(rb'<o:idmap\b[^>]*?\bdata="(\d+)', text)
        n = 1024 * (int(block[1]) if block else 1) + 1
    zs = [int(x) for x in re.findall(rb"z-index:\s*(-?\d+)", text)]
    shape = _shape(n, max(zs, default=0) + 1, step, platform).encode()
    if b'id="_x0000_t202"' not in text:
        first = re.search(rb"<v:shape\b(?!type)", text)
        at = first.start() if first else text.rindex(b"</xml>")
        text = text[:at] + _shape_type().encode() + text[at:]
    close = text.rindex(b"</xml>")
    return text[:close] + shape + text[close:]


# Threaded comments ------------------------------------------------------------------------------


def _person(edit: PackageEdit, workbook: str, name: str) -> str:
    """The id of the person named ``name``, listed in the workbook's persons part if new."""
    rels = edit.relationships(workbook)
    part = next((t for _, typ, t, ext in rels if typ == PERSON_REL and not ext), None)
    if part is not None and edit.exists(part):
        text = edit.read(part)
        for m in _PERSON.finditer(text):
            shown = _attr(m[2], b"displayName")
            if shown is not None and _unesc(shown.encode()) == name:
                found = _attr(m[2], b"id")
                if found:
                    return found
    else:
        part = "xl/persons/person.xml"
        text = (f'{DECLARATION}<personList xmlns="{THREADS_NS}" xmlns:x="{MAIN}"></personList>'
                ).encode()  # fmt: skip
        edit.add(part, text, PERSON_TYPE)
        edit.relate(workbook, part, PERSON_REL)
    pid = _uid()
    root = re.search(rb"<(" + _P + rb")personList\b[^>]*?(/?)>", text)
    if root is None:
        raise ValueError("the persons part has no list")
    p = root[1].decode()
    person = (f'<{p}person displayName="{_attr_esc(name)}" id="{pid}" userId="{_attr_esc(name)}" '
              'providerId="None"/>').encode()  # fmt: skip
    if root[2]:
        text = text[: root.start()] + root[0][:-2] + b">" + person + (
            f"</{p}personList>".encode()) + text[root.end() :]  # fmt: skip
    else:
        close = text.rindex(f"</{p}personList>".encode())
        text = text[:close] + person + text[close:]
    edit.set(part, text)
    return pid


def _add_thread(text: bytes, step: NoteStep, tid: str, person: Callable[[str], str]) -> bytes:
    assert step.thread is not None
    replies, when = step.thread
    root = re.search(rb"<(" + _P + rb")ThreadedComments\b[^>]*?(/?)>", text)
    if root is None:
        raise ValueError("the threaded comments part has no root")
    p = root[1].decode()
    ref = ref_of((step.row, step.column, step.row, step.column))
    at = _when(when)
    items = [(step.author, step.text, None)] + [(a, t, tid) for a, t in replies]
    out = ""
    for k, (author, body, parent) in enumerate(items):
        own = tid if k == 0 else _uid()
        parent_attr = f' parentId="{parent}"' if parent else ""
        out += (f'<{p}threadedComment ref="{ref}" dT="{at}" personId="{person(author)}" '
                f'id="{own}"{parent_attr}><{p}text>{_esc(body)}</{p}text>'
                f"</{p}threadedComment>")  # fmt: skip
    element = out.encode()
    if root[2]:
        return text[: root.start()] + root[0][:-2] + b">" + element + (
            f"</{p}ThreadedComments>".encode()) + text[root.end() :]  # fmt: skip
    for m in _THREAD.finditer(text):
        if _cell(_attr(m[2], b"ref") or "") > (step.row, step.column):
            return text[: m.start()] + element + text[m.start() :]
    close = text.rindex(f"</{p}ThreadedComments>".encode())
    return text[:close] + element + text[close:]


# The whole ------------------------------------------------------------------------------------


def _target(edit: PackageEdit, part: str, kind: str) -> str | None:
    return next((t for _, typ, t, ext in edit.relationships(part) if typ == kind and not ext),
                None)  # fmt: skip


def _vml_block(edit: PackageEdit) -> int:
    """One past the highest VML block (``o:idmap data``) the package's VML parts hold."""
    highest = 0
    for name in edit._names():
        if name.endswith(".vml") and edit.exists(name):
            for m in re.findall(rb'<o:idmap\b[^>]*?\bdata="([\d,\s]+)"', edit.read(name)):
                highest = max([highest, *(int(x) for x in re.findall(rb"\d+", m))])
    return highest + 1


def note_parts(edit: PackageEdit, part: str) -> tuple[str, str, str | None]:
    """Sheet ``part``'s VML and comments parts, made where it has none; the new VML's id or None."""
    vml = _target(edit, part, VML)  # made first: Excel relates it first (capture add_parts)
    vml_rid = None
    if vml is None or not edit.exists(vml):
        block = _vml_block(edit)
        vml = edit.free_name("xl/drawings/vmlDrawing{}.vml")
        edit.ensure_default("vml", VML_TYPE)
        edit.add(vml, _new_vml(block), None)
        vml_rid = edit.relate(part, vml, VML)
    comments = _target(edit, part, COMMENTS)
    if comments is None or not edit.exists(comments):
        comments = edit.free_name("xl/comments{}.xml")
        edit.add(comments, _new_comments(), COMMENTS_TYPE)
        edit.relate(part, comments, COMMENTS)
    return vml, comments, vml_rid


def thread_part(edit: PackageEdit, part: str) -> str:
    """Sheet ``part``'s threaded comments part, made where it has none."""
    threads = _target(edit, part, THREAD_REL)
    if threads is None or not edit.exists(threads):
        threads = edit.free_name("xl/threadedComments/threadedComment{}.xml")
        edit.add(threads, (f'{DECLARATION}<ThreadedComments xmlns="{THREADS_NS}" '
                           f'xmlns:x="{MAIN}"></ThreadedComments>').encode(),
                 THREAD_TYPE)  # fmt: skip
        edit.relate(part, threads, THREAD_REL)
    return threads


def prepare(
    edit: PackageEdit, part: str, workbook: str, steps: Sequence[NoteStep], platform: str
) -> tuple[
    dict[str, Callable[[bytes, bytes], bytes | None]],
    dict[str, tuple[Sequence[str], Callable[[bytes], bytes]]],
]:
    """Add ``steps``' notes (and threads) to the parts beside sheet ``part`` in ``edit``.

    Returns the sheet's hooks and inserts (``<legacyDrawing>`` where the sheet lacks one).

    Raises:
        ValueError: A note or thread on a cell that has one (cleared first by the caller for a
            note), or a part not as Excel writes it.
    """
    vml, comments, vml_rid = note_parts(edit, part)
    text = _declare_revision(edit.read(comments))
    shapes = edit.read(vml)
    threads_part = None
    taken = {_cell(_attr(m[2], b"ref") or "") for m in _COMMENT.finditer(text)}
    for step in steps:
        if (step.row, step.column) in taken:
            raise ValueError(f"{ref_of((step.row, step.column) * 2)} has a note already")
        taken.add((step.row, step.column))
        if step.thread is None:
            body = f"<r><rPr>{FONT[platform]}</rPr>{_t(step.text)}</r>"
            p = (re.search(rb"<(" + _P + rb")comments\b", text) or [b"", b""])[1].decode()
            body = re.sub(r"<(/?)(r|rPr|b|sz|color|rFont|charset|family|t)\b", rf"<\1{p}\2", body)
            text = _add_comment(text, step, body, step.author, None)
        else:
            tid = _uid()
            if threads_part is None:
                threads_part = thread_part(edit, part)
            notice = (
                NOTICE + step.text + "".join(f"\r\nReply:\r\n    {t}" for _, t in step.thread[0])
            )
            p = (re.search(rb"<(" + _P + rb")comments\b", text) or [b"", b""])[1].decode()
            body = f"<{p}t>{_esc(notice)}</{p}t>"
            text = _add_comment(text, step, body, f"tc={tid}", tid)
            edit.set(threads_part, _add_thread(
                edit.read(threads_part), step, tid,
                lambda name: _person(edit, workbook, name),
            ))  # fmt: skip
        shapes = _add_shape(shapes, step, platform)
    edit.set(comments, _authors_in_use_order(text))
    edit.set(vml, shapes)
    if vml_rid is None:
        return {}, {}
    rid = vml_rid

    def made(prefix: bytes) -> bytes:
        return b"<" + prefix + b'legacyDrawing r:id="' + rid.encode() + b'"/>'

    return {}, {"legacyDrawing": (AFTER, made)}


@dataclass(frozen=True)
class ReplyStep:
    """A reply to the threaded comment on ``(row, column)``, 1-based."""

    row: int
    column: int
    text: str
    author: str
    when: datetime.datetime | None = None


def add_replies(edit: PackageEdit, part: str, workbook: str, steps: Sequence[ReplyStep]) -> None:
    """Add ``steps``' replies to the threads of sheet ``part`` in ``edit``, as Excel adds one.

    As Excel's Reply adds one (capture ``reply_add``, Windows): a ``threadedComment`` with the
    thread's ``parentId``, after the thread's last reply, and in the thread's placeholder note a
    ``Reply:`` line with the text. Runs after the sheet's new notes and threads are written.

    Raises:
        ValueError: The cell has no threaded comment.
    """
    threads_part = _target(edit, part, THREAD_REL)
    comments = _target(edit, part, COMMENTS)
    for step in steps:
        ref = ref_of((step.row, step.column, step.row, step.column))
        if threads_part is None or not edit.exists(threads_part):
            raise ValueError(f"{ref} has no threaded comment")
        text = edit.read(threads_part)
        items = list(_THREAD.finditer(text))
        root = next(
            (m for m in items
             if _attr(m[2], b"ref") == ref and _attr(m[2], b"parentId") is None),
            None,
        )  # fmt: skip
        if root is None:
            raise ValueError(f"{ref} has no threaded comment")
        tid = _attr(root[2], b"id") or ""
        last = [m for m in items if m is root or _attr(m[2], b"parentId") == tid][-1]
        p = root[1].decode()
        pid = _person(edit, workbook, step.author)
        element = (f'<{p}threadedComment ref="{ref}" dT="{_when(step.when)}" personId="{pid}" '
                   f'id="{_uid()}" parentId="{tid}"><{p}text>{_esc(step.text)}</{p}text>'
                   f"</{p}threadedComment>").encode()  # fmt: skip
        edit.set(threads_part, text[: last.end()] + element + text[last.end() :])
        if comments is not None and edit.exists(comments):
            notes = edit.read(comments)
            for m in _COMMENT.finditer(notes):
                if _attr(m[2], b"ref") != ref:
                    continue
                body = m[0]
                close = body.rfind(b"</" + m[1] + b"t>")
                if close >= 0:
                    line = _esc(f"\r\nReply:\r\n    {step.text}").encode()
                    body = body[:close] + line + body[close:]
                    notes = notes[: m.start()] + body + notes[m.end() :]
                    edit.set(comments, notes)
                break
