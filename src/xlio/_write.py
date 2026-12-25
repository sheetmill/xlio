"""The surgical writer: a new package from a source package and new cached values.

Every part that does not change is copied byte for byte, compressed data included. A worksheet
whose formula cells get new values is rewritten by a streaming scan of its bytes: expat reports
where each ``<c>`` starts and ends, and only the ``t`` attribute and the ``<v>`` element of a
cell whose value changed are replaced; everything else, the cell's ``<f>`` included, is copied
as written, so namespace prefixes and extensions survive. Whether a value changed is decided
while streaming, against the value the file holds, so no change set is kept in memory. The
output is written to a temporary file next to the target and moved into place.

Values come in file terms, as the reader gives them: ``("n", float)``, ``("str", str)``,
``("b", bool)`` or ``("e", ErrorCode)``.
"""

from __future__ import annotations

import heapq
import itertools
import os
import posixpath
import re
import tempfile
import xml.parsers.expat
from collections.abc import Callable, Collection, Mapping, Sequence
from contextlib import AbstractContextManager, ExitStack
from pathlib import Path
from typing import BinaryIO, NamedTuple

from xlio import _calculated, _chain, ns
from xlio._book import Book
from xlio._calculated import CalculatedColumn
from xlio._cells import _column, unescape
from xlio._edit import PackageEdit
from xlio._errors import STORED, ErrorCode
from xlio._extent import Extent
from xlio._package import PackageError, ReadLimits
from xlio._richdata import RichErrors, SpillAt
from xlio._strings import CONTENT_TYPE as _STRINGS_TYPE
from xlio._strings import SHARED_STRINGS as _STRINGS_REL
from xlio._strings import SharedStrings
from xlio._strings import spool as _strings_spool

__all__ = [
    "Edit",
    "FileValue",
    "Lookup",
    "Translate",
    "number_text",
    "patch_cells",
    "text_escape",
    "write",
]

FileValue = tuple[str, float | str | bool | ErrorCode | SpillAt]
Lookup = Callable[[int, int], FileValue | None]
"""A sheet's new values: ``lookup(row, col)`` (1-based) for a formula cell, ``None`` to keep it."""

_CHUNK = 1 << 16
_SPOOL = 8 << 20  # a patched sheet larger than this goes to a temporary file
# The errors written as their text: those Excel reads back as the same pair (capture
# error_kinds), but #BUSY! as ERROR.TYPE 16, which a <v> cannot hold (it reads back as 0).
_FILE_ERRORS = frozenset({
    ErrorCode.NULL, ErrorCode.DIV0, ErrorCode.VALUE, ErrorCode.REF, ErrorCode.NAME, ErrorCode.NUM,
    ErrorCode.NA, ErrorCode.GETTING_DATA, STORED["#BUSY!"],
})  # fmt: skip
_SPACE = " \t\n"  # XML whitespace that can stand in a written text (CR is escaped)
_ZIP64_ABOVE = 2 << 30  # a rewritten part larger than this in the source reserves Zip64 room
_T_ATTR = re.compile(rb"""\s+t\s*=\s*(?:"[^"]*"|'[^']*')""")
# A cell's value-metadata pointer: Excel shows and saves the rich value it points to, not the
# cached value beside it, when a file is not recalculated on opening; a new value drops it.
_VM_ATTR = re.compile(rb"""\s+vm\s*=\s*(?:"[^"]*"|'[^']*')""")
_ESCAPED = re.compile(r"_(?=x[0-9A-Fa-f]{4}_)|[\x00-\x08\x0b-\x1f\ud800-\udfff￾￿]")
_CALC = re.compile(rb"<(?P<p>[\w.-]+:)?calcPr\b(?P<a>[^>]*?)(?P<e>/?)>")
_ON = (b"1", b"true")
_FULL = re.compile(rb"""\bfullCalcOnLoad\s*=\s*(?:"([^"]*)"|'([^']*)')""")
_ROOT = re.compile(rb"<(?P<p>[\w.-]+:)?workbook\b")
# Elements that follow calcPr in a workbook part (ECMA-376 CT_Workbook), and its end tag.
_AFTER_CALC = (
    b"oleSize",
    b"customWorkbookViews",
    b"pivotCaches",
    b"smartTagPr",
    b"smartTagTypes",
    b"webPublishing",
    b"fileRecoveryPr",
    b"webPublishObjects",
    b"extLst",
)


def number_text(value: float) -> str:
    """A number as a file stores it: the shortest exact text, integral values without ``.0``."""
    if value.is_integer() and abs(value) < 2**53:
        return str(int(value))
    return repr(value).replace("e", "E")


def _escape_char(m: re.Match[str]) -> str:
    ch = m[0]
    return "_x005F_" if ch == "_" else f"_x{ord(ch):04X}_"


def text_escape(text: str) -> str:
    """Text as an element's content: XML escapes, and OOXML's ``_xHHHH_`` for what XML cannot hold.

    A carriage return is escaped too (XML would read it as a line feed), and a literal
    ``_xHHHH_`` gets its underscore escaped, so it reads back as written.
    """
    text = _ESCAPED.sub(_escape_char, text)
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


_ATTRIBUTE_ESCAPED = re.compile(r"_(?=x[0-9A-Fa-f]{4}_)|[\x00-\x1f\ud800-\udfff\ufffe\uffff]")


def attribute_escape(text: str) -> str:
    """Text as an attribute's value, in the form Excel writes a pivot cache's and a table's.

    Every control character, tab and line breaks included, as ``_xhhhh_`` in lower case, and the
    underscore of a literal ``_xHHHH_`` as ``_x005f_`` (capture ``pivot_control_text``); then XML's
    escapes.
    """
    text = _ATTRIBUTE_ESCAPED.sub(
        lambda m: "_x005f_" if m[0] == "_" else f"_x{ord(m[0]):04x}_", text
    )
    return (
        text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")
    )


_UNSAFE = re.compile(r"[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")
_FORMULA_ESCAPED = re.compile(r"[\x00-\x08\x0b-\x1f\ud800-\udfff\ufffe\uffff]")


def formula_escape(text: str) -> str:
    """Text taken in file form (a formula) as an element's content.

    The characters XML cannot hold, and a carriage return, as ``_xHHHH_``; nothing else of the text
    changes, so that a formula read from a file is written back as it was.
    """
    text = _FORMULA_ESCAPED.sub(lambda m: f"_x{ord(m[0]):04X}_", text)
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def refuse_unsafe(text: str, what: str) -> None:
    """Refuse text a part without OOXML's ``_xHHHH_`` form cannot hold.

    Raises:
        ValueError: A control character other than a tab or a line break, named with ``what``.
    """
    found = _UNSAFE.search(text)
    if found is not None:
        raise ValueError(f"{what} holding the control character U+{ord(found[0]):04X}")


def _same(old_type: str, old: str | None, new: FileValue) -> bool:
    kind, value = new
    if old is None:
        return False
    if kind == "n":
        if old_type != "n" or not old:
            return False
        try:
            return float(old) == value
        except ValueError:
            return False
    if kind == "str":
        return old_type == "str" and unescape(old) == value
    if kind == "b":
        return old_type == "b" and (old in ("1", "true")) == value
    if kind == "e":
        return old_type == "e" and STORED.get(old) == value
    return old_type == kind and old == value


def _value_element(prefix: bytes, new: FileValue) -> bytes:
    kind, value = new
    if kind == "n":
        assert isinstance(value, float)
        text = number_text(value)
    elif kind == "b":
        text = "1" if value else "0"
    elif kind == "str":
        assert isinstance(value, str)
        text = text_escape(value)
    else:
        # Excel caches the newer errors (#SPILL!, #CALC!, ...) as #VALUE!, the real one in a
        # rich value, and refuses a file holding them written plainly (capture errors); a
        # written file holds #VALUE!, as other readers see it. So does an error a <v> would
        # read back as another pair (#BUSY! 16, #VALUE! 1).
        assert isinstance(value, ErrorCode | SpillAt)
        text = value.text if value in _FILE_ERRORS else "#VALUE!"
    # Excel drops leading and trailing whitespace of a <v> not marked to preserve it.
    space = b""
    if kind == "str" and text and (text[0] in _SPACE or text[-1] in _SPACE):
        space = b' xml:space="preserve"'
    return b"<" + prefix + b"v" + space + b">" + text.encode("utf-8") + b"</" + prefix + b"v>"


def _check_encoding(head: bytes, name: str) -> None:
    if head.startswith((b"\xff\xfe", b"\xfe\xff")):
        raise PackageError(f"{name}: UTF-16 parts are not written")
    m = re.match(rb"(?:\xef\xbb\xbf)?<\?xml[^>]*encoding\s*=\s*[\"']([^\"']+)", head)
    if m and m[1].lower().replace(b"_", b"-") not in (b"utf-8", b"utf8"):
        raise PackageError(f"{name}: {m[1].decode('ascii', 'replace')} parts are not written")


class Edit(NamedTuple):
    """A cell changed through the API, in file terms.

    ``formula`` is the formula's file-form text, or ``None`` for a constant; ``value`` is the
    constant, or the formula's cached value (``None``: a blank cell, or no cached value).
    ``array_ref`` makes the formula an array formula over that range (``"B1:B5"``), a
    dynamic array with ``dynamic`` (marked with the dynamic-array cell metadata).
    """

    formula: str | None
    value: FileValue | None
    array_ref: str | None = None
    dynamic: bool = False
    inline: bool = False
    """A fill's value: text is written as a formula's cached string (``t="str"``), as Excel
    writes the text an array formula fills (capture ``spill_text``), not to the shared strings."""
    style: int | None = None
    """The cell format (``s``) the cell takes; ``None`` keeps the cell's own."""
    recalculate: bool = False
    """The formula marked for Excel to recalculate (``ca="1"``, ``aca="1"`` on an array)."""


class Restyle(NamedTuple):
    """A cell given another cell format (``s``), its content kept.

    A cell the sheet lacks is added, empty, with it.
    """

    style: int


class Blank(NamedTuple):
    """A cell emptied (value and formula dropped) and given cell format ``style``.

    With ``style`` 0 the cell is removed; a cell the sheet lacks is added, empty, with it.
    """

    style: int


Cell = Edit | Restyle | Blank


class Layout(NamedTuple):
    """What a sheet's layout changes outside its cells (private; built by ``_layout``).

    ``rows`` maps a row number to the attributes its ``<row>`` takes (``None`` removes one); a
    row the sheet lacks is added. ``cols`` and ``merges`` take the sheet's ``<cols>`` or
    ``<mergeCells>`` element as written (``None`` when absent) and the namespace prefix, and
    give the element to write in its place (``b""`` for none, ``None`` to leave it).
    """

    rows: Mapping[int, Mapping[str, str | None]]
    cols: Callable[[bytes | None, bytes], bytes | None] | None = None
    merges: Callable[[bytes | None, bytes], bytes | None] | None = None
    sheet_format: Callable[[bytes | None, bytes], bytes | None] | None = None
    elements: Mapping[str, Callable[[bytes, bytes], bytes | None]] | None = None
    """Hooks by a worksheet child's name, called on every such element as written (with the
    namespace prefix): the element to write in its place (``b""`` for none, ``None`` to leave
    it)."""
    inserts: Mapping[str, tuple[Collection[str], Callable[[bytes], bytes]]] | None = None
    """Worksheet children to add where the sheet has none: by name, the children that follow it
    in the schema and the element to write (given the namespace prefix), written before the
    first of those, or at the worksheet's end."""


# A row's attributes in the schema's order (ECMA-376 Part 1, 18.3.1.73), as Excel writes them
# (capture layout_apply); others (x14ac:dyDescent) after them.
_ROW_ORDER = ("r", "spans", "s", "customFormat", "ht", "hidden", "customHeight", "outlineLevel",
              "collapsed", "thickTop", "thickBot", "ph")  # fmt: skip
_ANY_ATTR = re.compile(rb"""\s+([\w:.-]+)\s*=\s*("[^"]*"|'[^']*')""")
# The worksheet's children that follow mergeCells (ECMA-376 Part 1, 18.3.1.99).
_AFTER_MERGES = frozenset({
    "phoneticPr", "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions",
    "pageMargins", "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "customProperties",
    "cellWatches", "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF",
    "drawingHF", "picture", "oleObjects", "controls", "webPublishItems", "tableParts", "extLst",
})  # fmt: skip


def with_attrs(
    tag: bytes, changes: Mapping[str, str | None], order: Sequence[str] = _ROW_ORDER
) -> bytes:
    """A start tag with attributes set or removed (``None``), the rest kept as written.

    A new attribute goes before the first one written that comes after it in ``order``; names
    not in ``order`` count as coming after every name in it.
    """
    closed = tag.endswith(b"/>")
    inner = tag[1 : -2 if closed else -1]
    m = re.match(rb"[^\s/>]+", inner)
    assert m is not None
    name, rest = m[0], inner[m.end() :]

    def written(key: str, value: str) -> bytes:
        return b' %s="%s"' % (key.encode(), value.encode())

    out: list[tuple[str, bytes]] = []
    for a in _ANY_ATTR.finditer(rest):
        key = a[1].decode()
        if key not in changes:
            out.append((key, a[0]))
        elif (value := changes[key]) is not None:
            out.append((key, written(key, value)))
    rank = {n: k for k, n in enumerate(order)}
    for key, value in changes.items():
        if value is None or any(n == key for n, _ in out):
            continue
        mine = rank.get(key, len(order))
        at = next((k for k, (n, _) in enumerate(out) if rank.get(n, len(order)) > mine), len(out))
        out.insert(at, (key, written(key, value)))
    body = b"".join(raw for _, raw in out)
    return b"<" + name + body + (b"/>" if closed else b">")


_S_ATTR = re.compile(rb"""\s+s\s*=\s*(?:"[^"]*"|'[^']*')""")


def _restyled(cell: bytes, style: int) -> bytes:
    """A ``<c>`` element as written, its ``s`` set to ``style`` in place (0 drops it).

    A cell without ``s`` gets it after ``r``, where Excel writes it.
    """
    end = cell.index(b">")
    tag, rest = cell[:end], cell[end:]
    value = b' s="%d"' % style if style else b""
    if _S_ATTR.search(tag):
        return _S_ATTR.sub(lambda m: value, tag, count=1) + rest
    r = re.search(rb"""\sr\s*=\s*(?:"[^"]*"|'[^']*')""", tag)
    at = r.end() if r is not None else len(tag.rstrip(b"/"))
    return tag[:at] + value + tag[at:] + rest


Translate = Callable[[str, int, int, int, int], str]
"""``translate(text, row, col, to_row, to_col)``: a formula moved between 0-based cells."""
Rich = Callable[[ErrorCode | SpillAt], "int | None"]
"""The ``vm`` an error is written with when Excel keeps it in a rich value, else ``None``."""


_MARKS = re.compile(rb"""\s+a?ca\s*=\s*(?:"[^"]*"|'[^']*')""")


def _marked(f: bytes, array: bool) -> bytes:
    """A ``<f>`` element marked for Excel to recalculate its cell.

    ``ca="1"``, and ``aca="1"`` after ``t`` on an array formula's master, as Excel orders them;
    marks it had are replaced.
    """
    end = f.index(b">")
    closed = f[end - 1 : end] == b"/"
    tag = _MARKS.sub(b"", f[: end - 1 if closed else end]).rstrip()
    if array:  # aca after t, as Excel writes it (capture ``spill_merge``)
        tag = re.sub(rb"""(\bt\s*=\s*(?:"array"|'array'))""", rb'\1 aca="1"', tag, count=1)
    tag += b' ca="1"'
    return tag + (b"/>" if closed else b">") + f[end + 1 :]


def _vm_attr(value: FileValue | None, rich: Rich | None) -> bytes:
    """The ``vm`` attribute of a cell holding ``value``, if it is an error held in a rich value."""
    if rich is None or value is None or value[0] != "e":
        return b""
    assert isinstance(value[1], ErrorCode | SpillAt)
    vm = rich(value[1])
    return b' vm="%d"' % vm if vm is not None else b""


_R_NS = b"http://schemas.openxmlformats.org/officeDocument/2006/relationships"
# A worksheet's children whose writers refer to relationships as r:id.
_R_ELEMENTS = frozenset({"tableParts", "drawing", "legacyDrawing", "legacyDrawingHF",
                         "hyperlinks", "picture", "oleObjects", "controls"})  # fmt: skip
_AC_NS = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/ac"
_DESCENT = "x14ac:dyDescent"  # a row's descent, as Layout rows name it: the sheet's prefix written
_REF_ATTR = re.compile(rb"""\bref\s*=\s*(?:"[^"]*"|'[^']*')""")
_DROP_ATTRS = re.compile(rb"""\s+(?:t|cm|vm|spans)\s*=\s*(?:"[^"]*"|'[^']*')""")


def _letters(col: int) -> str:
    out = ""
    while col:
        col, rest = divmod(col - 1, 26)
        out = chr(65 + rest) + out
    return out


def _edit_xml(
    prefix: bytes,
    row: int,
    col: int,
    edit: Edit,
    attrs: bytes = b"",
    cm: str | None = None,
    rich: Rich | None = None,
    mark: bool = False,
    strings: SharedStrings | None = None,
) -> bytes:
    """A ``<c>`` element for an edited cell; ``attrs`` are the original ones to keep (``s``).

    ``cm`` is the cell-metadata index that marks a dynamic array in this workbook, and ``rich``
    gives the ``vm`` of an error written as a rich value.
    """
    p = prefix
    ref = f"{_letters(col)}{row}".encode()
    if not attrs:
        attrs = b' r="' + ref + b'"'
    if edit.style is not None:  # set in place, or after r
        attrs = _restyled(b"<c" + attrs + b">", edit.style)[2:-1]
    value = edit.value
    vm = _vm_attr(value, rich)
    if edit.formula is not None:
        f_attrs = b""
        t = b"" if value is None or value[0] == "n" else b' t="' + value[0].encode() + b'"'
        meta = b""
        if edit.array_ref is not None:  # aca between t and ref, as Excel writes it (spill_merge)
            f_attrs = b' t="array"' + (b' aca="1"' if mark else b"")
            f_attrs += b' ref="' + edit.array_ref.encode() + b'"'
            if edit.dynamic and cm is not None:
                meta = b' cm="' + cm.encode() + b'"'  # after t, as Excel writes it (spill_text)
        if mark:
            f_attrs += b' ca="1"'
        body = text_escape(edit.formula).encode("utf-8")
        f = b"<" + p + b"f" + f_attrs + b">" + body + b"</" + p + b"f>"
        if value is None:
            return b"<" + p + b"c" + attrs + meta + b">" + f + b"</" + p + b"c>"
        v = _value_element(p, value)
        return b"<" + p + b"c" + attrs + t + meta + vm + b">" + f + v + b"</" + p + b"c>"
    if value is None:
        return b"<" + p + b"c" + attrs + b"/>" if b" s=" in attrs else b""
    kind, data = value
    if kind == "str" and edit.inline:  # a fill's text: a formula's cached string (spill_text)
        assert isinstance(data, str)
        return b"<" + p + b"c" + attrs + b' t="str">' + _value_element(p, value) + b"</" + p + b"c>"
    if kind == "str" and strings is not None:
        assert isinstance(data, str)
        index = str(strings.index(data)).encode()
        return (
            b"<"
            + p
            + b"c"
            + attrs
            + b' t="s"><'
            + p
            + b"v>"
            + index
            + b"</"
            + p
            + b"v></"
            + p
            + b"c>"
        )
    if kind == "str":
        assert isinstance(data, str)
        text = text_escape(data)
        outer = bool(text) and (text[0] in _SPACE or text[-1] in _SPACE)
        space = b' xml:space="preserve"' if outer else b""
        inner = b"<" + p + b"is><" + p + b"t" + space + b">" + text.encode("utf-8")
        inner += b"</" + p + b"t></" + p + b"is>"
        return b"<" + p + b"c" + attrs + b' t="inlineStr">' + inner + b"</" + p + b"c>"
    t = b"" if kind == "n" else b' t="' + kind.encode() + b'"'
    return b"<" + p + b"c" + attrs + t + vm + b">" + _value_element(p, value) + b"</" + p + b"c>"


class Fill(NamedTuple):
    """A range of constant cells to write, as an array formula fills them (1-based, inclusive).

    ``value_at(row, col)`` gives each cell's value when it is written, so the range's cells are
    never held at once; an edit of the same cell takes precedence.
    """

    r1: int
    c1: int
    r2: int
    c2: int
    value_at: Callable[[int, int], FileValue | None]


class _Pending:
    """The cells still to write into a sheet, row by row and column by column: edits and fills."""

    def __init__(
        self,
        edits: Mapping[tuple[int, int], Cell],
        fills: Sequence[Fill],
        rows: Collection[int] = (),
    ) -> None:
        self.edits = dict(edits)
        self.columns: dict[int, list[int]] = {}
        for r, c in sorted(self.edits):
            self.columns.setdefault(r, []).append(c)
        self.fills = list(fills)
        self._next = [(0, 0)] * len(self.fills)  # per fill: (row, next column not written)
        merged = heapq.merge(
            self.columns, sorted(rows), *(range(f.r1, f.r2 + 1) for f in self.fills)
        )
        self._rows = (r for r, _ in itertools.groupby(merged))
        self._row: int | None = next(self._rows, None)

    def next_row(self) -> int | None:
        """The first row not yet reached that has cells to write."""
        return self._row

    def reach_row(self) -> int | None:
        """Pass that row (its cells are written as the row is copied or inserted)."""
        row, self._row = self._row, next(self._rows, None)
        return row

    def _cursor(self, k: int, row: int) -> int:
        at, column = self._next[k]
        return column if at == row else self.fills[k].c1

    def has(self, row: int) -> bool:
        """Whether row ``row`` has cells left to write."""
        if self.columns.get(row):
            return True
        return any(
            f.r1 <= row <= f.r2 and self._cursor(k, row) <= f.c2 for k, f in enumerate(self.fills)
        )

    def take(self, row: int, below: int | None) -> list[tuple[int, Cell]]:
        """The cells of ``row`` left to write with a column below ``below`` (all for ``None``)."""
        limit = 1 << 30 if below is None else below
        out: dict[int, Cell] = {}
        columns = self.columns.get(row)
        while columns and columns[0] < limit:
            c = columns.pop(0)
            edit = self.edits.pop((row, c), None)
            if edit is not None:
                out[c] = edit
        for k, f in enumerate(self.fills):
            if not f.r1 <= row <= f.r2:
                continue
            start = self._cursor(k, row)
            stop = min(f.c2, limit - 1)
            for c in range(start, stop + 1):
                if c not in out and (row, c) not in self.edits:
                    out[c] = Edit(None, f.value_at(row, c), inline=True)
            self._next[k] = (row, max(start, stop + 1))
        return sorted(out.items())

    def pop(self, row: int, col: int) -> Cell | None:
        """The edit for a cell the sheet holds, if any, now written."""
        edit = self.edits.pop((row, col), None)
        if edit is not None:
            columns = self.columns.get(row)
            if columns and col in columns:
                columns.remove(col)
        for k, f in enumerate(self.fills):
            if f.r1 <= row <= f.r2 and f.c1 <= col <= f.c2:
                if edit is None and self._cursor(k, row) <= col:
                    edit = Edit(None, f.value_at(row, col), inline=True)
                self._next[k] = (row, max(self._cursor(k, row), col + 1))
        return edit

    def __bool__(self) -> bool:
        return bool(self.edits) or self._row is not None


def patch_cells(
    source: BinaryIO,
    write: Callable[[bytes], object],
    lookup: Lookup | None,
    name: str = "sheet",
    edits: Mapping[tuple[int, int], Cell] | None = None,
    translate: Translate | None = None,
    cm: str | None = None,
    fills: Sequence[Fill] = (),
    value_errors: Mapping[int, ErrorCode] | None = None,
    rich: Rich | None = None,
    recalculate: Collection[tuple[int, int]] = (),
    layout: Layout | None = None,
    strings: SharedStrings | None = None,
    reopen: Callable[[], AbstractContextManager[BinaryIO]] | None = None,
    formulas_gone: set[tuple[int, int]] | None = None,
) -> int:
    """Copy a worksheet part, replacing the cached values of formula cells that changed.

    ``edits`` replace or add cells, keyed ``(row, col)`` (1-based), and ``fills`` add ranges of
    constant cells, each value made when it is written; a cell or row the part does not hold is
    inserted in order. When the master of a shared formula is edited, its other cells get their
    own formula text, through ``translate``. ``value_errors`` maps a ``vm`` value to the error
    its rich value stands for (``Book.value_errors``): a formula cell caching ``#VALUE!`` with it
    holds that error, and given the same error it is left as it is, ``vm`` and all, as Excel
    keeps its own record. ``layout`` changes rows' attributes, ``<cols>`` and ``<mergeCells>``.
    ``<dimension>`` is kept current (``_extent``); ``reopen`` opens the part again when
    ``source`` cannot seek and an edit may narrow it. ``formulas_gone`` receives each cell whose
    formula an edit replaces with a constant or empties. Returns the number of cells changed.
    """
    row_attrs = layout.rows if layout is not None else {}
    remaining = _Pending(edits or {}, fills, row_attrs)
    # a write of values alone skips what inserts cells and rows
    editing = bool(edits or fills or layout)
    hooks = {
        "sheetFormatPr": layout.sheet_format if layout is not None else None,
        "cols": layout.cols if layout is not None else None,
        "mergeCells": layout.merges if layout is not None else None,
    }
    held: tuple[str, int] | None = None  # an element replaced whole, and where it starts
    elements = (layout.elements if layout is not None else None) or {}
    inserts = dict((layout.inserts if layout is not None else None) or {})
    extent = Extent(edits or {}, fills, row_attrs) if editing else None
    if extent is not None:
        extent.prepare(source, reopen)
    dropping = False  # the row being copied is dropped, emptied by the edits
    descent = b""  # the sheet's x14ac:dyDescent, written on each row added (sheet_extent)
    ac_prefix: str | None = None  # the prefix the sheet declares for x14ac's namespace

    def row_changes(r: int) -> dict[str, str | None]:
        """Row ``r``'s attribute changes, a descent under the sheet's own prefix (or none)."""
        changes = dict(row_attrs[r])
        if _DESCENT in changes:
            value = changes.pop(_DESCENT)
            if ac_prefix is not None:
                changes[f"{ac_prefix}:dyDescent"] = value
        return changes

    depth = 0
    dissolved: dict[str, tuple[int, int, str]] = {}  # shared index -> master (row, col, text)
    buf = bytearray()
    base = 0  # absolute offset of buf[0]; everything before it has been written out
    patches: list[tuple[int, int, bytes]] = []
    safe = 0  # bytes before this offset are final
    count = 0
    row = col = 0
    prefix = b""
    in_c = False
    # Rows and cells are matched by name only in <sheetData>, outside an <extLst> there: a form
    # control's place is written <xdr:row>, after the cells.
    in_rows = False
    skipped = 0  # the depth of an <extLst> among the rows and cells
    c_start = c_tag_end = 0
    c_name = ""
    c_attrs: dict[str, str] = {}
    f_attrs: dict[str, str] | None = None
    f_start = f_end = 0
    cf_extensions: list[int] = []
    f_text: list[str] | None = None
    v_start = v_end = -1
    v_text: list[str] | None = None
    v_preserve = False
    collect = 0  # 1 <v>, 2 <f>

    def end_of(index: int, empty: bool) -> int:
        if empty:
            return index
        return buf.index(b">", index - base) + 1 + base

    def new_cells(r: int, below: int | None) -> bytes:
        """The edited cells of row ``r`` not yet written, with columns below ``below``."""
        nonlocal count
        out = bytearray()  # appended in place: a bytes += would copy all of it each time
        for c, edit in remaining.take(r, below):
            if isinstance(edit, (Restyle, Blank)):
                if edit.style:
                    ref = _letters(c).encode()
                    out += b"<" + prefix + b'c r="%s%d" s="%d"/>' % (ref, r, edit.style)
            else:
                out += _edit_xml(
                    prefix,
                    r,
                    c,
                    edit,
                    cm=cm,
                    rich=rich,
                    mark=(r, c) in recalculate or edit.recalculate,
                    strings=strings,
                )
            count += 1
        return bytes(out)

    def new_rows(below: int | None) -> bytes:
        out = bytearray()
        while (r := remaining.next_row()) is not None and (below is None or r < below):
            remaining.reach_row()
            cells = new_cells(r, None)
            tag = b"<" + prefix + b'row r="' + str(r).encode() + b'">'
            if r in row_attrs:
                tag = with_attrs(tag, row_changes(r))
            if b"dyDescent=" not in tag:
                tag = tag[:-1] + descent + b">"
            if cells:
                out += tag + cells + b"</" + prefix + b"row>"
            elif r in row_attrs:
                out += tag[:-1] + b"/>"
        return bytes(out)

    def hook(kind: str, element: bytes | None, at: int, end: int, qname: str) -> None:
        """Replace (or, with no element, insert at ``at``) a ``<cols>`` or ``<mergeCells>``."""
        call = hooks.pop(kind, None)
        if call is None:
            return
        new = call(element, prefix_of(qname))
        if kind == "sheetFormatPr" and new is not None:  # a descent under the sheet's prefix
            ac = (ac_prefix or "").encode()
            new = re.sub(rb' x14ac:dyDescent="[^"]*"',
                          lambda m: m[0].replace(b"x14ac", ac) if ac else b"",
                          new)  # fmt: skip
        if new is not None and new != element:
            patches.append((at, end, new))

    empties: list[bool] = []

    def start(qname: str, attrs: dict[str, str]) -> None:
        nonlocal safe, row, col, prefix, in_c, c_start, c_tag_end, c_name, c_attrs
        nonlocal f_attrs, f_start, f_end, f_text, v_start, v_end, v_text, v_preserve, collect
        nonlocal held, depth, descent, dropping, ac_prefix, in_rows, skipped
        index = p.CurrentByteIndex
        # Where the start tag ends, and whether it is an empty element (inline: once per element).
        end = buf.index(b">", index - base) + 1
        empty = buf[end - 2] == 0x2F  # "/"
        end += base
        empties.append(empty)
        depth += 1
        if not in_c and held is None:
            safe = index
        n = qname.rpartition(":")[2]
        if depth == 1:  # the worksheet: where x14ac's prefix is declared
            ac_prefix = next((k[6:] for k, v in attrs.items()
                              if k.startswith("xmlns:") and v == _AC_NS), None)  # fmt: skip
            # an element written with r:id on a sheet whose root binds no r (openpyxl's): the
            # root declares it, as Excel's roots do
            touched = {*(k for k, v in hooks.items() if v is not None), *inserts, *elements}
            if editing and touched & _R_ELEMENTS and "xmlns:r" not in attrs:
                at = end - (2 if empty else 1)
                patches.append((at, at, b' xmlns:r="' + _R_NS + b'"'))
        if depth == 2 and editing and held is None and inserts:  # an element to add, if absent
            inserts.pop(n, None)
            for added, (following, make) in list(inserts.items()):
                if n in following:
                    patches.append((index, index, make(prefix_of(qname))))
                    del inserts[added]
        if depth == 2 and editing and held is None:  # a child of the worksheet
            if n in ("cols", "sheetData"):  # no <sheetFormatPr>: one goes before them
                hook("sheetFormatPr", None, index, index, qname)
            if (n in hooks and hooks[n] is not None) or n in elements:
                held = (n, index)  # replaced whole at its end
            elif n == "sheetData":
                hook("cols", None, index, index, qname)  # no <cols>: one goes before sheetData
            elif n in _AFTER_MERGES:
                hook("mergeCells", None, index, index, qname)
            elif n == "dimension" and extent is not None:
                new_ref = extent.ref(attrs.get("ref", ""))
                if new_ref is not None:
                    tag = _REF_ATTR.sub(
                        b'ref="' + new_ref.encode() + b'"',
                        bytes(buf[index - base : end - base]),
                        count=1,
                    )
                    patches.append((index, end, tag))  # fmt: skip
            elif n == "sheetFormatPr":
                for k, v in attrs.items():
                    if k.endswith(":dyDescent"):
                        descent = b" " + k.encode() + b'="' + v.encode() + b'"'
        if n == "ext" and attrs.get("uri") == ns.EXT_CONDITIONAL_FORMATTINGS:
            cf_extensions.append(index)
            if len(cf_extensions) > 1:  # Excel refuses it (capture cf_ext_twice): never written
                raise PackageError(
                    f"{name}: two conditional-formatting extensions, which Excel refuses"
                )
        if not in_rows:
            if n == "sheetData" and depth == 2:
                in_rows = True
                prefix = qname.rpartition(":")[0].encode()
                prefix = prefix + b":" if prefix else b""
                if empty and remaining.next_row() is not None:
                    tag = bytes(buf[index - base : end - 2 - base]).rstrip() + b">"
                    tag += new_rows(None) + b"</" + qname.encode() + b">"
                    patches.append((index, end, tag))
        elif n == "c" and not in_c:
            ref = attrs.get("r")
            if ref:
                row, ref_col = _column(ref)
                # A column off the grid is placed by position, as the reader and Excel do.
                col = ref_col if 1 <= ref_col <= 16_384 else col + 1
            else:
                col += 1
            if editing and remaining.has(row):
                cells = new_cells(row, col)
                if cells:
                    patches.append((index, index, cells))
            in_c = True
            c_start, c_tag_end, c_name, c_attrs = index, end, qname, attrs
            f_attrs, f_start, f_end, f_text = None, 0, 0, None
            v_start, v_end, v_text = -1, -1, None
        elif n == "row" and not in_c:
            r = attrs.get("r")
            if r and not (r.isdigit() and r.isascii() and len(r) <= 7):
                raise PackageError(f"not a row number: {r[:40]!r}")
            row = int(r) if r else row + 1
            col = 0
            dropping = extent is not None and row in extent.emptied  # as Excel (sheet_extent)
            rows = new_rows(row) if editing else b""
            if rows:
                patches.append((index, index, rows))
            if editing and remaining.next_row() == row:
                remaining.reach_row()
                written = tag = bytes(buf[index - base : end - base])
                if remaining.has(row):
                    tag = _DROP_ATTRS.sub(b"", tag)
                if row in row_attrs:
                    tag = with_attrs(tag, row_changes(row))
                if empty and remaining.has(row):  # <row r="5"/>: the row's new cells go inside
                    tag = tag[:-2].rstrip() + b">" + new_cells(row, None)
                    tag += b"</" + qname.encode() + b">"
                if dropping:
                    tag = b""
                if tag != written:
                    patches.append((index, end, tag))
            elif dropping:
                patches.append((index, end, b""))
        elif in_c and n == "f":
            f_attrs, f_start, f_end = attrs, index, end
            f_text = []
            collect = 2
        elif in_c and n == "v":
            v_start = index
            v_text = []
            v_preserve = attrs.get("xml:space") == "preserve"
            collect = 1
        elif n == "extLst":
            in_rows, skipped = False, depth

    def end(qname: str) -> None:
        nonlocal safe, in_c, f_end, v_end, collect, count, held, depth, in_rows, skipped
        index = p.CurrentByteIndex
        empty = empties.pop()
        depth -= 1
        n = qname.rpartition(":")[2]
        if held is not None:
            if depth == 1 and n == held[0]:
                at, held = held[1], None
                stop = end_of(index, empty)
                whole = bytes(buf[at - base : stop - base])
                if n in elements and n not in hooks:
                    rewritten = elements[n](whole, prefix_of(qname))
                    if rewritten is not None and rewritten != whole:
                        patches.append((at, stop, rewritten))
                else:
                    hook(n, whole, at, stop, qname)
                safe = stop
            return
        if skipped:
            if depth < skipped:
                in_rows, skipped = True, 0
            if not in_c:
                safe = index
            return
        if not in_c:
            in_row = in_rows
            if depth == 1 and n == "sheetData":
                in_rows = False
            if not editing:
                pass
            elif depth == 0:  # the worksheet's end tag: no element after mergeCells
                hook("mergeCells", None, index, index, qname)
                for _, make in inserts.values():
                    patches.append((index, index, make(prefix_of(qname))))
                inserts.clear()
            elif n == "row" and in_row:
                cells = new_cells(row, None)
                if dropping and not empty:
                    patches.append((index, end_of(index, empty), b""))
                elif cells and not empty:
                    patches.append((index, index, cells))
            elif n == "sheetData" and depth == 1 and not empty:
                rows = new_rows(None)
                if rows:
                    patches.append((index, index, rows))
            safe = index
            return
        if n == "f":
            f_end = end_of(index, empty)
            collect = 0
        elif n == "v":
            v_end = end_of(index, empty)
            collect = 0
        elif n == "c" and qname == c_name:
            c_end = end_of(index, empty)
            in_c = False
            safe = c_end
            shared = f_attrs is not None and f_attrs.get("t") == "shared"
            si = f_attrs.get("si") if f_attrs is not None else None
            edit = remaining.pop(row, col) if editing else None
            if strings is not None and isinstance(edit, (Edit, Blank)) and c_attrs.get("t") == "s":
                strings.released += 1  # the cell no longer refers to the shared strings
            if (
                formulas_gone is not None
                and f_attrs is not None
                and (isinstance(edit, Blank) or (isinstance(edit, Edit) and edit.formula is None))
            ):
                formulas_gone.add((row, col))
            if isinstance(edit, Blank):
                ref = _letters(col).encode()
                blank = b'<%sc r="%s%d" s="%d"/>' % (prefix, ref, row, edit.style)
                patches.append((c_start, c_end, blank if edit.style else b""))
                count += 1
                return
            if isinstance(edit, Restyle):
                cell = bytes(buf[c_start - base : c_end - base])
                patches.append((c_start, c_end, _restyled(cell, edit.style)))
                count += 1
                return
            if edit is not None:
                if shared and si is not None and f_attrs is not None and f_attrs.get("ref"):
                    dissolved[si] = (row, col, "".join(f_text or ()))
                attrs = _DROP_ATTRS.sub(b"", bytes(buf[c_start - base : c_tag_end - base]))
                attrs = attrs[attrs.index(b" ") : -1] if b" " in attrs else b""
                attrs = attrs.rstrip(b"/").rstrip()
                marked = (row, col) in recalculate or edit.recalculate
                patches.append(
                    (c_start, c_end,
                     _edit_xml(prefix, row, col, edit, attrs, cm, rich, marked, strings))
                )  # fmt: skip
                count += 1
                return
            new_f = None
            if shared and si in dissolved and not (f_attrs or {}).get("ref"):
                if translate is None:
                    raise PackageError(
                        f"{name}: the master of shared formula {si} is replaced while "
                        f"{_letters(col)}{row} keeps it: write every cell of the group"
                    )
                assert si is not None
                r0, c0, text = dissolved[si]
                moved = translate(text, r0 - 1, c0 - 1, row - 1, col - 1)
                new_f = b"<" + prefix + b"f>" + text_escape(moved).encode("utf-8")
                new_f += b"</" + prefix + b"f>"
            if f_attrs is not None and (row, col) in recalculate:
                unmarked = bytes(buf[f_start - base : f_end - base])
                marked_f = _marked(new_f or unmarked, f_attrs.get("t") == "array")
                if marked_f != unmarked:
                    new_f = marked_f
            new = lookup(row, col) if (f_attrs is not None and lookup is not None) else None
            if new is not None:
                old = "".join(v_text) if v_text is not None else None
                if old is not None and not v_preserve and c_attrs.get("t") == "str":
                    old = old.strip(_SPACE)  # as Excel reads it
                old_type, vm = c_attrs.get("t", "n"), c_attrs.get("vm")
                if vm is None:
                    if _same(old_type, old, new):
                        new = None
                elif old_type == "e" and old == "#VALUE!" and value_errors:
                    # with a vm, the value shown is the rich value's: unchanged only while it
                    # is the same error, else rewritten without the vm
                    stands = value_errors.get(_int_or_none(vm) or 0)  # vm counts from 1
                    if stands is not None and new == ("e", stands):
                        new = None
            if new is not None or new_f is not None:
                patches.append((c_start, c_end, _patched(new, new_f, c_end)))
                count += 1

    def _patched(new: FileValue | None, new_f: bytes | None, c_end: int) -> bytes:
        tag = bytes(buf[c_start - base : c_tag_end - base])
        if new is not None:
            tag = _VM_ATTR.sub(b"", _T_ATTR.sub(b"", tag))
            if new[0] != "n":
                tag = tag[:-1] + b' t="' + new[0].encode() + b'"' + _vm_attr(new, rich) + b">"
        pieces: list[tuple[int, int, bytes]] = []
        if new_f is not None:
            pieces.append((f_start, f_end, new_f))
        if new is not None:
            value = _value_element(prefix_of(c_name), new)
            if v_start >= 0:
                pieces.append((v_start, v_end, value))
            else:
                at = f_end or c_tag_end
                pieces.append((at, at, value))
        out = tag
        position = c_tag_end
        for s, e, data in sorted(pieces, key=lambda x: x[0]):
            out += bytes(buf[position - base : s - base]) + data
            position = max(position, e)
        return out + bytes(buf[position - base : c_end - base])

    def text(data: str) -> None:
        if collect == 1 and v_text is not None:
            v_text.append(data)
        elif collect == 2 and f_text is not None:
            f_text.append(data)

    def flush(upto: int) -> None:
        nonlocal base
        position = base
        while patches and patches[0][0] < upto:
            s, e, data = patches.pop(0)
            write(bytes(buf[position - base : s - base]))
            write(data)
            position = e
        write(bytes(buf[position - base : upto - base]))
        del buf[: upto - base]
        base = upto

    p = xml.parsers.expat.ParserCreate()
    p.buffer_text = True
    p.StartElementHandler, p.EndElementHandler, p.CharacterDataHandler = start, end, text
    first = True
    try:
        while chunk := source.read(_CHUNK):
            if first:
                _check_encoding(chunk[:200], name)
                first = False
            buf += chunk
            p.Parse(chunk, False)
            flush(max(safe, base))
        p.Parse(b"", True)
    except xml.parsers.expat.ExpatError as exc:
        raise PackageError(f"{name}: {exc}") from exc
    flush(base + len(buf))
    if remaining:
        raise PackageError(f"{name}: no sheetData to hold the edited cells")
    return count


def prefix_of(qname: str) -> bytes:
    """The namespace prefix of an element name, with its colon (``b""`` for none)."""
    prefix = qname.rpartition(":")[0].encode()
    return prefix + b":" if prefix else b""


def _int_or_none(text: str) -> int | None:
    try:
        return int(text)
    except ValueError:
        return None


def _no_full_calc_on_load(workbook: bytes) -> bytes | None:
    """The workbook part without a set ``fullCalcOnLoad``, as Excel saves a file; else ``None``."""
    m = _CALC.search(workbook)
    full = _FULL.search(m["a"]) if m else None
    if m is None or full is None or (full[1] if full[1] is not None else full[2]) not in _ON:
        return None
    attrs = re.sub(rb"""\s+fullCalcOnLoad\s*=\s*(?:"[^"]*"|'[^']*')""", b"", m["a"])
    tag = b"<" + (m["p"] or b"") + b"calcPr" + attrs + m["e"] + b">"
    return workbook[: m.start()] + tag + workbook[m.end() :]


def _full_calc_on_load(workbook: bytes) -> bytes | None:
    """The workbook part with ``<calcPr fullCalcOnLoad="1">``; ``None`` when it already has it."""
    m = _CALC.search(workbook)
    if m:
        attrs = m["a"]
        full = _FULL.search(attrs)
        if full:
            value = full[1] if full[1] is not None else full[2]
            if value in _ON:
                return None
            attrs = attrs[: full.start()] + b'fullCalcOnLoad="1"' + attrs[full.end() :]
        else:
            attrs = attrs + b' fullCalcOnLoad="1"'
        tag = b"<" + (m["p"] or b"") + b"calcPr" + attrs + m["e"] + b">"
        return workbook[: m.start()] + tag + workbook[m.end() :]
    root = _ROOT.search(workbook)
    prefix = (root["p"] or b"") if root else b""
    element = b"<" + prefix + b'calcPr fullCalcOnLoad="1"/>'
    names = b"|".join(re.escape(prefix + n) for n in _AFTER_CALC)
    end_tag = rb"</" + re.escape(prefix) + rb"workbook\s*>"
    after = re.search(rb"<(?:" + names + rb")\b|" + end_tag, workbook)
    if after is None:
        raise PackageError("the workbook part has no end tag")
    return workbook[: after.start()] + element + workbook[after.start() :]


def _without(data: bytes, element: bytes, attribute: bytes, value: str) -> bytes:
    """``data`` without the empty elements ``element`` whose ``attribute`` is ``value``."""
    pattern = (
        rb"<(?:[\w.-]+:)?"
        + element
        + rb"\b[^>]*?\b"
        + attribute
        + rb"""\s*=\s*["']"""
        + re.escape(value.encode("utf-8"))
        + rb"""["'][^>]*?/>"""
    )
    return re.sub(pattern, b"", data)


# The metadata part a workbook needs for dynamic-array formulas, as Excel writes it (captured
# by xlrecalc: https://github.com/sheetmill/xlrecalc/blob/main/tests/captures/arrays.tsv):
# cell metadata 1 is a dynamic array.
METADATA = (
    b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
    b'<metadata xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
    b'xmlns:xda="http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray">'
    b'<metadataTypes count="1"><metadataType name="XLDAPR" minSupportedVersion="120000" copy="1" '
    b'pasteAll="1" pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" '
    b'clearComments="1" assign="1" coerce="1" cellMeta="1"/></metadataTypes>'
    b'<futureMetadata name="XLDAPR" count="1"><bk><extLst>'
    b'<ext uri="{bdbb8cdc-fa1e-496e-a857-3c3f30c029c3}">'
    b'<xda:dynamicArrayProperties fDynamic="1" fCollapsed="0"/></ext></extLst></bk>'
    b'</futureMetadata><cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>'
    b"</metadata>"
)
_METADATA_TYPE = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata"
_METADATA_CONTENT = "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"


def write(
    source: str | os.PathLike[str] | BinaryIO,
    target: str | os.PathLike[str],
    values: Mapping[str, Lookup],
    *,
    edits: Mapping[str, Mapping[tuple[int, int], Cell]] | None = None,
    fills: Mapping[str, Sequence[Fill]] | None = None,
    translate: Translate | None = None,
    recalculate: Mapping[str, Collection[tuple[int, int]]] | None = None,
    drop_calc_chain: bool = False,
    full_calc_on_load: bool | None = True,
    limits: ReadLimits | None = None,
    replace: Mapping[str, bytes | Callable[[], bytes]] | None = None,
    layouts: Mapping[str, Layout] | None = None,
    calculated: Mapping[str, Mapping[str, CalculatedColumn | None]] | None = None,
) -> int:
    """Write ``source`` to ``target`` with new cached values, atomically; may be the same file.

    ``values`` maps sheet names to lookups for formula results; ``edits`` maps sheet names to
    the cells changed through the API, and ``fills`` to the ranges array formulas fill.
    ``drop_calc_chain`` removes the calculation chain (its part, relationship and content type);
    without it the chain is pruned as Excel's save prunes it. ``replace`` gives whole parts, a
    callable one made after the sheets are written (the styles a layout's columns add then).
    With ``full_calc_on_load`` the workbook asks Excel to recalculate when it opens the file;
    without it a request the file holds is removed, as Excel removes it when it saves. Returns
    the number of cells changed. ``layouts`` maps sheet names to their layout changes;
    ``calculated`` table names to their columns' calculated formulas.
    """
    target = Path(target)
    layouts = layouts or {}
    with Book(source, limits) as book, ExitStack() as stack:
        edit = PackageEdit(book.package)
        count = apply(
            book, edit, stack, values, edits=edits, fills=fills, translate=translate,
            recalculate=recalculate, drop_calc_chain=drop_calc_chain,
            full_calc_on_load=full_calc_on_load, replace=replace, layouts=layouts,
            calculated=calculated,
        )  # fmt: skip
        edit.save(target, source)
    return count


def _prune_chain(
    edit: PackageEdit, workbook_part: str, gone: Mapping[str, set[tuple[int, int]]]
) -> None:
    """The calculation chain without the entries of cells that lost their formula (``_chain``)."""
    rels = edit.relationships(workbook_part)
    chain = next((t for _, typ, t, ext in rels if typ.endswith("/calcChain") and not ext), None)
    if chain is None or not edit.exists(chain):
        return
    ids = _chain.sheet_ids(edit.read(workbook_part), {rid: t for rid, _, t, ext in rels if not ext})
    pruned = _chain.prune(
        edit.read(chain), {ids[part]: cells for part, cells in gone.items() if part in ids}
    )
    if pruned is None:
        edit.remove(chain)
    else:
        edit.set(chain, pruned)


def apply(
    book: Book,
    edit: PackageEdit,
    stack: ExitStack,
    values: Mapping[str, Lookup],
    *,
    edits: Mapping[str, Mapping[tuple[int, int], Cell]] | None = None,
    fills: Mapping[str, Sequence[Fill]] | None = None,
    translate: Translate | None = None,
    recalculate: Mapping[str, Collection[tuple[int, int]]] | None = None,
    drop_calc_chain: bool = False,
    full_calc_on_load: bool | None = True,
    replace: Mapping[str, bytes | Callable[[], bytes]] | None = None,
    layouts: Mapping[str, Layout] | None = None,
    calculated: Mapping[str, Mapping[str, CalculatedColumn | None]] | None = None,
) -> int:
    """Make :func:`write`'s changes in ``edit``, an edit of ``book``'s package; nothing is saved.

    Sheets and the shared strings are read as ``edit`` holds them and rewritten into temporary
    files ``stack`` keeps open until the package is saved. Returns the number of cells changed.
    """
    count = 0
    edits = edits or {}
    fills = fills or {}
    layouts = layouts or {}
    package = book.package
    recalculate = recalculate or {}
    names = set(values) | set(edits) | set(fills) | set(recalculate) | set(layouts)
    parts = {book.sheet(n).part: n for n in names}
    part_values = {book.sheet(n).part: values.get(n) for n in names}
    part_edits = {book.sheet(n).part: edits.get(n) for n in names}
    part_fills = {book.sheet(n).part: fills.get(n, ()) for n in names}
    part_marks = {book.sheet(n).part: frozenset(recalculate.get(n, ())) for n in names}
    part_layouts = {book.sheet(n).part: layouts.get(n) for n in names}
    workbook_part = book.workbook_part
    for part, data in (replace or {}).items():  # whole parts, such as the styles
        if not callable(data):
            edit.set(part, data)
    if calculated:  # first: a name that does not exist refuses the write before any work
        _calculated.apply(edit, workbook_part, [s.part for s in book.sheets], calculated)
    if full_calc_on_load is not None:  # None: the workbook part as it is
        flag = _full_calc_on_load if full_calc_on_load else _no_full_calc_on_load
        new_workbook = flag(edit.read(workbook_part))
        if new_workbook is not None:
            edit.set(workbook_part, new_workbook)
    if drop_calc_chain:
        for _, typ, chain, external in edit.relationships(workbook_part):
            if typ.endswith("/calcChain") and not external and edit.exists(chain):
                edit.remove(chain)
    added_metadata: str | None = None  # a metadata part this write adds for dynamic arrays
    cm = None
    if any(isinstance(e, Edit) and e.dynamic for cells in edits.values() for e in cells.values()):
        if book.dynamic_cm:
            cm = str(min(book.dynamic_cm))
        elif not any(
            typ.endswith("/sheetMetadata")
            for typ, _, _ in package.relationships(workbook_part).values()
        ):
            cm = "1"
            meta = posixpath.join(posixpath.dirname(workbook_part), "metadata.xml")
            edit.relate(workbook_part, meta, _METADATA_TYPE)
            edit.add(meta, METADATA, _METADATA_CONTENT)
            added_metadata = meta
        # else: a metadata part without the dynamic-array type: legacy array formulas
    # The sheets first, each into a temporary file, so the parts their errors' rich values
    # extend are final before the package is written in its own order.
    rich = RichErrors(package, workbook_part, edit.read(added_metadata) if added_metadata else None)
    # Text goes to the shared strings, as Excel writes it (capture string_apply).
    wanted = {
        e.value[1]
        for cells in edits.values()
        for e in cells.values()
        if isinstance(e, Edit) and e.formula is None and e.value is not None
        and e.value[0] == "str" and not e.inline and isinstance(e.value[1], str)
    }  # fmt: skip
    strings_part = next(
        (t for _, typ, t, ext in edit.relationships(workbook_part)
         if typ.endswith("/sharedStrings") and not ext),
        None,
    )  # fmt: skip
    stored = strings_part is not None and edit.exists(strings_part)

    def open_strings() -> BinaryIO:
        assert strings_part is not None
        return edit.open_part(strings_part)  # type: ignore[return-value]

    strings = SharedStrings(open_strings if stored else None, wanted, text_escape)
    touching = bool(edits or fills)
    gone: dict[str, set[tuple[int, int]]] = {}
    for name in parts:
        spool = stack.enter_context(tempfile.SpooledTemporaryFile(max_size=_SPOOL))  # noqa: SIM115
        with edit.open_part(name) as stream:
            changed = patch_cells(
                stream,
                spool.write,
                part_values[name],
                name,
                part_edits[name],
                translate,
                cm,
                part_fills[name],
                book.value_errors,
                rich.vm,
                part_marks[name],
                part_layouts[name],
                strings if touching else None,
                lambda name=name: edit.open_part(name),  # type: ignore[misc]
                gone.setdefault(name, set()),
            )
        if changed or part_layouts[name] is not None:
            edit.set_stream(name, spool)  # type: ignore[arg-type]
            count += changed
    if strings.changed and stored and strings_part is not None:
        strings_out = stack.enter_context(_strings_spool())
        strings.write_part(strings_out)
        edit.set_stream(strings_part, strings_out)
    elif strings.references and strings_part is not None:  # related, but not stored
        edit.add(strings_part, strings.new_part(), _STRINGS_TYPE)
    elif strings.references:  # the workbook had no shared strings: they are made
        part = posixpath.join(posixpath.dirname(workbook_part), "sharedStrings.xml")
        if edit.exists(part):
            part = edit.free_name(part.removesuffix(".xml") + "{}.xml")
        edit.add(part, strings.new_part(), _STRINGS_TYPE)
        edit.relate(workbook_part, part, _STRINGS_REL)
    rich.finish(edit, added_metadata)
    for part, data in (replace or {}).items():  # made once the sheets are: a layout's formats
        if callable(data):
            edit.set(part, data())
    if any(gone.values()) and not drop_calc_chain:
        _prune_chain(edit, workbook_part, gone)
    return count
