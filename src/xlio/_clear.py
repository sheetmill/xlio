"""A range's hyperlinks, notes and threaded comments, and conditional formats taken away.

Behind ``xlio.edit``'s ``Sheet.clear_hyperlinks``, ``clear_notes`` and
``clear_conditional_formats``, as Excel's Clear menu does them (Clear Hyperlinks, Clear Comments,
Clear Formats), then saves (``tests/captures/windows/clear_ops.tsv`` and ``clear_cuts.tsv``,
Excel for Windows; captures ``clear_ops``, ``clear_cuts`` and ``clear_threads``, their Mac twins,
which write the same, links aside):

- A hyperlink any cell of the range touches goes whole, a link over several cells included; its
  external relationship goes when no other link uses it, the ``<hyperlinks>`` element when it
  empties, and the sheet's relationships part when nothing else is related.
- A note in the range goes with its VML shape, and a threaded comment on such a cell with its
  replies (its placeholder note is one of the notes). An author no note names any more goes,
  the others renumbered. With no note left, the comments part goes, and the VML part with the
  sheet's ``<legacyDrawing>`` when it holds no other shape; with no threaded comment left, the
  threaded-comments part goes. The workbook's persons part stays. The boxes left keep their
  order, their ``z-index`` numbered 1, 2, ... (a VML part with other shapes beside the notes is
  not captured: they are numbered with them).
- A conditional format's ranges lose the cells cleared: each area the range touches is cut into
  the rows above it, the rows below, then the columns left and right of it within its rows; the
  first piece takes the area's place, the others go together where the list ended before the
  cut, so the pieces of a later area come before an earlier one's. When the first area of a
  data bar's or a color scale's ranges is then a single cell, it changes places with the
  second. A format whose ranges empty goes with its rules; an Excel 2010 format in the
  extension list is cut alike, and the extension goes when it empties.

- Data validation (Data Validation's Clear All, ``clear_data_validations``; captures ``dv_clear``,
  Excel for Mac, and ``tests/captures/windows/dv_clear.tsv``): each rule's ranges lose the cells
  cleared, the areas the range does not touch kept first, in order, then the pieces of each area
  it cuts (above, below, left, right); a rule whose ranges empty goes, ``<dataValidations>`` with
  its last rule; a rule in the extension's ``x14:dataValidations`` is cut alike, the extension
  going when it empties.

Not captured, and done here the same way: icon sets taken as data bars and color scales are;
a block of rules of several kinds cut as a cell rule's.
"""

from __future__ import annotations

import re
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from typing import Literal

import xlio
from xlio._edit import PackageEdit

__all__ = ["ClearStep", "cut", "prepare"]

Box = tuple[int, int, int, int]  # first row, first column, last row, last column; 1-based
Hook = Callable[[bytes, bytes], bytes | None]
_VISUAL = {"dataBar", "colorScale", "iconSet"}
_P = rb"(?:[\w.-]+:)?"


@dataclass(frozen=True)
class ClearStep:
    """One clear of a sheet's range: ``kind`` taken out of ``box``."""

    kind: Literal["hyperlinks", "notes", "conditional_formats", "data_validations"]
    box: Box
    pivots: bool = True
    """A pivot table's rules are cut too (no table of the sheet accounts for them)."""
    after: bool = False
    """Made after a pivot table of the sheet was laid out anew in the same edit."""


def _column(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def _letters(col: int) -> str:
    out = ""
    while col:
        col, rest = divmod(col - 1, 26)
        out = chr(65 + rest) + out
    return out


def parse_box(ref: str) -> Box | None:
    """``"B2:C3"`` or ``"B2"`` as a box; ``None`` for what is not one."""
    m = re.fullmatch(r"\$?([A-Z]{1,3})\$?(\d+)(?::\$?([A-Z]{1,3})\$?(\d+))?", ref.upper())
    if m is None:
        return None
    r1, c1 = int(m[2]), _column(m[1])
    r2, c2 = (int(m[4]), _column(m[3])) if m[3] else (r1, c1)
    return min(r1, r2), min(c1, c2), max(r1, r2), max(c1, c2)


def ref_of(box: Box) -> str:
    r1, c1, r2, c2 = box
    first = f"{_letters(c1)}{r1}"
    return first if (r1, c1) == (r2, c2) else f"{first}:{_letters(c2)}{r2}"


def _meets(a: Box, b: Box) -> bool:
    return a[0] <= b[2] and b[0] <= a[2] and a[1] <= b[3] and b[1] <= a[3]


def _pieces(a: Box, c: Box) -> list[Box]:
    """``a`` without ``c``: the rows above, the rows below, then left and right of it."""
    r1, c1, r2, c2 = a
    i1, j1, i2, j2 = max(r1, c[0]), max(c1, c[1]), min(r2, c[2]), min(c2, c[3])
    out = []
    if i1 > r1:
        out.append((r1, c1, i1 - 1, c2))
    if i2 < r2:
        out.append((i2 + 1, c1, r2, c2))
    if j1 > c1:
        out.append((i1, c1, i2, j1 - 1))
    if j2 < c2:
        out.append((i1, j2 + 1, i2, c2))
    return out


def cut(areas: Sequence[Box], c: Box, *, visual: bool = False) -> list[Box]:
    """``areas`` without the cells of ``c``, in the order Excel writes them (module docstring)."""
    out = list(areas)
    end = len(out)
    k = 0
    while k < end:
        if not _meets(out[k], c):
            k += 1
            continue
        pieces = _pieces(out[k], c)
        if not pieces:
            del out[k]
            end -= 1
            continue
        out[k] = pieces[0]
        out[end:end] = pieces[1:]
        k += 1
    if visual and len(out) > 1 and out[0][0] == out[0][2] and out[0][1] == out[0][3]:
        out[0], out[1] = out[1], out[0]
    return out


def cut_validation(areas: Sequence[Box], c: Box) -> list[Box]:
    """``areas`` without the cells of ``c``, as Clear All leaves a validation's ranges."""
    kept = [a for a in areas if not _meets(a, c)]
    return kept + [p for a in areas if _meets(a, c) for p in _pieces(a, c)]


def _sqref(
    text: str, boxes: Sequence[Box], visual: bool, cutter: Callable[..., list[Box]] | None = None
) -> str | None:
    """A space-separated range list after ``boxes`` are cleared in turn; ``None`` if unchanged."""
    areas = [parse_box(r) for r in text.split()]
    if any(a is None for a in areas):
        return None  # a list xlio cannot read: left as written
    known = [a for a in areas if a is not None]
    if not any(_meets(a, b) for a in known for b in boxes):
        return None
    for box in boxes:
        known = cut_validation(known, box) if cutter is not None else cut(known, box, visual=visual)
    return " ".join(ref_of(a) for a in known)


# Conditional formats --------------------------------------------------------------------------

_PIVOT = re.compile(rb'^<[^>]*\bpivot="(?:1|true)"')


def _cf_hook(boxes: Sequence[Box], pivots: Sequence[Box] | None = None) -> Hook:
    """``pivots``: the cells the rules of a pivot table's fields lose (``None``: as the others)."""

    def hook(element: bytes, prefix: bytes) -> bytes | None:
        head = re.match(rb"<[^>]*>", element)
        own = pivots is not None and head is not None and _PIVOT.match(head[0])
        m = re.search(rb'\bsqref="([^"]*)"', head[0]) if head else None
        if m is None:
            return None
        kinds = set(re.findall(rb"<" + _P + rb'cfRule\b[^>]*?\btype="([^"]*)"', element))
        visual = bool(kinds) and {k.decode() for k in kinds} <= _VISUAL
        new = _sqref(m[1].decode(), pivots if own and pivots is not None else boxes, visual)
        if new is None:
            return None
        if not new:
            return b""
        return element[: m.start(1)] + new.encode() + element[m.end(1) :]

    return hook


def _ext_hook(boxes: Sequence[Box], pivots: Sequence[Box] | None = None) -> Hook:
    """``pivots``: as for :func:`_cf_hook`."""
    block = re.compile(
        rb"<(" + _P + rb")conditionalFormatting\b[^>]*>.*?</\1conditionalFormatting>", re.S
    )

    def one(m: re.Match[bytes]) -> bytes:
        text = m[0]
        sq = re.search(rb"<(" + _P + rb")sqref>([^<]*)</\1sqref>", text)
        if sq is None:
            return text
        own = pivots is not None and _PIVOT.match(text)
        kinds = set(re.findall(rb"<" + _P + rb'cfRule\b[^>]*?\btype="([^"]*)"', text))
        visual = bool(kinds) and {k.decode() for k in kinds} <= _VISUAL
        new = _sqref(sq[2].decode(), pivots if own and pivots is not None else boxes, visual)
        if new is None:
            return text
        if not new:
            return b""
        return text[: sq.start(2)] + new.encode() + text[sq.end(2) :]

    def hook(element: bytes, prefix: bytes) -> bytes | None:
        if b"conditionalFormattings" not in element:
            return None
        new = block.sub(one, element)
        if new == element:
            return None
        # An emptied list of formats takes its extension with it, an emptied extLst itself.
        new = re.sub(
            rb"<(" + _P + rb")ext\b[^>]*>\s*<(" + _P + rb")conditionalFormattings>\s*"
            rb"</\2conditionalFormattings>\s*</\1ext>",
            b"",
            new,
        )
        if not re.search(rb"<" + _P + rb"ext\b", new):
            return b""
        return new

    return hook


# Data validation ------------------------------------------------------------------------------

_DV = re.compile(rb"<(" + _P + rb")dataValidation\b[^>]*?(?:/>|>.*?</\1dataValidation>)", re.S)


def _dv_hook(boxes: Sequence[Box]) -> Hook:
    def one(m: re.Match[bytes]) -> bytes:
        head = re.match(rb"<[^>]*>", m[0])
        sq = re.search(rb'\bsqref="([^"]*)"', head[0]) if head else None
        if sq is None:
            return m[0]
        new = _sqref(sq[1].decode(), boxes, False, cut_validation)
        if new is None:
            return m[0]
        return m[0][: sq.start(1)] + new.encode() + m[0][sq.end(1) :] if new else b""

    def hook(element: bytes, prefix: bytes) -> bytes | None:
        new = _DV.sub(one, element)
        if new == element:
            return None
        n = len(_DV.findall(new))
        if not n:
            return b""
        return re.sub(rb'\bcount="\d*"', b'count="%d"' % n, new, count=1)

    return hook


def _dv_ext_hook(boxes: Sequence[Box]) -> Hook:
    rule = re.compile(rb"<(" + _P + rb")dataValidation\b[^>]*>.*?</\1dataValidation>", re.S)

    def one(m: re.Match[bytes]) -> bytes:
        sq = re.search(rb"<(" + _P + rb")sqref>([^<]*)</\1sqref>", m[0])
        if sq is None:
            return m[0]
        new = _sqref(sq[2].decode(), boxes, False, cut_validation)
        if new is None:
            return m[0]
        return m[0][: sq.start(2)] + new.encode() + m[0][sq.end(2) :] if new else b""

    def hook(element: bytes, prefix: bytes) -> bytes | None:
        block = re.search(rb"<(" + _P + rb")dataValidations\b[^>]*>.*?</\1dataValidations>",
                          element, re.S)  # fmt: skip
        if block is None:
            return None
        new_block = rule.sub(one, block[0])
        if new_block == block[0]:
            return None
        n = len(rule.findall(new_block))
        new_block = re.sub(rb'\bcount="\d*"', b'count="%d"' % n, new_block, count=1)
        new = element[: block.start()] + (new_block if n else b"") + element[block.end() :]
        # An emptied list of rules takes its extension with it, an emptied extLst itself.
        new = re.sub(rb"<(" + _P + rb")ext\b[^>]*>\s*</\1ext>", b"", new)
        if not re.search(rb"<" + _P + rb"ext\b", new):
            return b""
        return new

    return hook


def _chain(first: Hook | None, then: Hook) -> Hook:
    if first is None:
        return then

    def hook(element: bytes, prefix: bytes) -> bytes | None:
        out = first(element, prefix)
        element = element if out is None else out
        if not element:
            return out
        second = then(element, prefix)
        return out if second is None else second

    return hook


# Hyperlinks -----------------------------------------------------------------------------------


_LINK = re.compile(rb"<" + _P + rb"hyperlink\b[^>]*?(?:/>|>.*?</" + _P + rb"hyperlink>)", re.S)


def _touched(ref: str, boxes: Sequence[Box]) -> bool:
    box = parse_box(ref)
    return box is not None and any(_meets(box, b) for b in boxes)


def _links_hook(boxes: Sequence[Box]) -> Hook:
    def hook(element: bytes, prefix: bytes) -> bytes | None:
        def keep(m: re.Match[bytes]) -> bytes:
            ref = re.search(rb'\bref="([^"]*)"', m[0])
            return b"" if ref is not None and _touched(ref[1].decode(), boxes) else m[0]

        new = _LINK.sub(keep, element)
        if new == element:
            return None
        return new if _LINK.search(new) else b""

    return hook


def _unrelate(edit: PackageEdit, source: str, rid: str) -> None:
    """Remove relationship ``rid`` of ``source``, and its relationships part when it empties."""
    from xlio._edit import rels_part, without_empty

    rels = rels_part(source)
    if not edit.exists(rels):
        return
    data = without_empty(edit.read(rels), b"Relationship", b"Id", rid)
    if re.search(rb"<" + _P + rb"Relationship\b", data):
        edit.set(rels, data)
    else:
        edit.remove(rels)


def _drop_empty_rels(edit: PackageEdit, source: str) -> None:
    """Remove ``source``'s relationships part when it relates nothing any more, as Excel does."""
    from xlio._edit import rels_part

    rels = rels_part(source)
    if edit.exists(rels) and not re.search(rb"<" + _P + rb"Relationship\b", edit.read(rels)):
        edit.remove(rels)


# Notes ----------------------------------------------------------------------------------------


_COMMENT = re.compile(
    rb"<(" + _P + rb")comment\b([^>]*?)(?:/>|>.*?</\1comment>)", re.S
)  # fmt: skip
_AUTHOR = re.compile(rb"<(" + _P + rb")author>(.*?)</\1author>", re.S)
_SHAPE = re.compile(rb"<v:shape\b(?!type).*?</v:shape>\s*", re.S)
_THREAD = re.compile(
    rb"<(" + _P + rb")threadedComment\b([^>]*?)(?:/>|>.*?</\1threadedComment>)", re.S
)  # fmt: skip


def _attr(attrs: bytes, name: bytes) -> str | None:
    m = re.search(rb"\b" + name + rb'="([^"]*)"', attrs)
    return m[1].decode() if m else None


def _notes(edit: PackageEdit, part: str, boxes: Sequence[Box], hooks: dict[str, Hook]) -> None:
    rels = edit.relationships(part)

    def target(kind: str) -> str | None:
        return next((t for _, typ, t, ext in rels if typ.endswith("/" + kind) and not ext), None)

    comments, vml, threads = target("comments"), target("vmlDrawing"), target("threadedComment")
    gone: set[tuple[int, int]] = set()
    if comments is not None and edit.exists(comments):
        text = edit.read(comments)
        kept, used = [], []
        for m in _COMMENT.finditer(text):
            ref = _attr(m[2], b"ref") or ""
            box = parse_box(ref)
            if box is not None and any(_meets(box, b) for b in boxes):
                gone.add(box[:2])
            else:
                kept.append(m)
                used.append(int(_attr(m[2], b"authorId") or 0))
        if gone:
            if not kept:
                edit.remove(comments)
            else:
                edit.set(comments, _comments_kept(text, kept, used))
    if gone and vml is not None and edit.exists(vml):
        text = edit.read(vml)

        def keep(m: re.Match[bytes]) -> bytes:
            shape = m[0]
            if b'ObjectType="Note"' not in shape:
                return shape
            row = re.search(rb"<x:Row>\s*(\d+)\s*</x:Row>", shape)
            col = re.search(rb"<x:Column>\s*(\d+)\s*</x:Column>", shape)
            if row and col and (int(row[1]) + 1, int(col[1]) + 1) in gone:
                return b""
            return shape

        new = _SHAPE.sub(keep, text)
        if new != text:  # the boxes left numbered 1, 2, ... in order, as Excel's save numbers them
            order = iter(range(1, len(text) + 1))
            new = re.sub(rb"(?<=[;\"\s])z-index:\s*-?\d+",
                         lambda m: b"z-index:%d" % next(order), new)  # fmt: skip
        if not _SHAPE.search(new):
            edit.remove(vml)
            hooks["legacyDrawing"] = lambda element, prefix: b""
        elif new != text:
            edit.set(vml, new)
    if threads is not None and edit.exists(threads):
        text = edit.read(threads)
        new = _THREAD.sub(lambda m: b"" if _touched(_attr(m[2], b"ref") or "", boxes) else m[0],
                          text)  # fmt: skip
        if new != text:
            if _THREAD.search(new):
                edit.set(threads, new)
            else:
                edit.remove(threads)


def _comments_kept(text: bytes, kept: Sequence[re.Match[bytes]], used: Sequence[int]) -> bytes:
    """The comments part with only ``kept``, its unused authors dropped and the rest renumbered."""
    authors = list(_AUTHOR.finditer(text))
    order = [k for k in sorted(set(used)) if k < len(authors)]
    renumber = {old: new for new, old in enumerate(order)}
    first = _first_comment(text)
    if authors:
        head = text[: authors[0].start()] + b"".join(authors[k][0] for k in order)
        head += text[authors[-1].end() : first]
    else:
        head = text[:first]
    body = b""
    for m in kept:
        old = int(_attr(m[2], b"authorId") or 0)
        new = renumber.get(old, old)
        body += re.sub(rb'\bauthorId="\d+"', b'authorId="%d"' % new, m[0], count=1)
    return head + body + text[_last_comment_end(text) :]


def _first_comment(text: bytes) -> int:
    m = _COMMENT.search(text)
    return m.start() if m else len(text)


def _last_comment_end(text: bytes) -> int:
    end = 0
    for m in _COMMENT.finditer(text):
        end = m.end()
    return end


# The whole ------------------------------------------------------------------------------------


def prepare(
    edit: PackageEdit, sheet: xlio.Sheet, part: str, steps: Sequence[ClearStep]
) -> dict[str, Hook]:
    """Make ``steps``' changes to the parts beside sheet ``part`` in ``edit``.

    Returns the hooks that change the sheet's own elements, by element name: empty when nothing
    there changes.
    """
    hooks: dict[str, Hook] = {}
    links = [s.box for s in steps if s.kind == "hyperlinks"]
    if links:
        stored = sheet.hyperlinks
        gone = [h for h in stored if _touched(h.ref, links)]
        if gone:
            kept = {h.relationship_id for h in stored if h not in gone}
            for rid in {h.relationship_id for h in gone if h.relationship_id} - kept:
                _unrelate(edit, part, rid)
            hooks["hyperlinks"] = _links_hook(links)
    notes = [s.box for s in steps if s.kind == "notes"]
    if notes:
        _notes(edit, part, notes, hooks)
    if notes:
        _drop_empty_rels(edit, part)
    cleared = [s for s in steps if s.kind == "conditional_formats"]
    if cleared:
        formats, own = [s.box for s in cleared], [s.box for s in cleared if s.pivots]
        touched = any(
            _touched(ref, formats) for cf in sheet.conditional_formats for ref in cf.sqref.split()
        )
        if touched or any(s.after for s in cleared):
            hooks["conditionalFormatting"] = _cf_hook(formats, own)
            hooks["extLst"] = _ext_hook(formats, own)
    rules = [s.box for s in steps if s.kind == "data_validations"]
    if rules:
        touched = any(
            _touched(ref, rules) for v in sheet.data_validations for ref in v.sqref.split()
        )
        if touched:
            hooks["dataValidations"] = _dv_hook(rules)
            hooks["extLst"] = _chain(hooks.get("extLst"), _dv_ext_hook(rules))
    return hooks
