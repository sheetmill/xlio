"""An ``.xlsb`` package as the xlsx package that holds the same workbook.

:class:`BinaryPackage` gives the workbook's binary parts ([MS-XLSB]) as XML parts: the workbook,
its sheets with their cells, formulas, layout, rules and links, the shared strings, the styles, the
cell metadata. A part is converted as it is read, a record at a time, so reading a
large sheet takes no more memory than reading an xlsx file's; the bytes read and the bytes written
both count against the :class:`~xlio._package.ReadLimits`.

What is not converted is said: in the part it belongs to, as an element that the reader lists as
unparsed (:class:`~xlio._binary._markup.NotRead`).
"""

from __future__ import annotations

import functools
import io
import posixpath
import struct
from collections.abc import Callable, Iterator, Sequence
from dataclasses import dataclass, field
from typing import ClassVar, Literal

from xlio import ns
from xlio._binary._filters import Filters
from xlio._binary._kinds import counted, extension, kinds, opened, within
from xlio._binary._layout import (
    Layout,
    Lists,
    book_protection,
    book_view,
    file_sharing,
    row_look,
)
from xlio._binary._markup import (
    HEAD,
    NAMESPACES,
    Font,
    NotRead,
    attribute,
    escaped,
    preserved,
)
from xlio._binary._pivots import Name, Selection, cache_xml, field_forms, records_xml
from xlio._binary._pivots import table_xml as pivot_xml
from xlio._binary._records import LONGEST_NAME, Fields, double, limited, records, utf16
from xlio._binary._rules import Rules
from xlio._binary._side import comments_xml, link_xml, table_xml
from xlio._binary._slicers import BookLists, SheetLists, slicer_cache_xml, slicers_xml
from xlio._binary._styles import font as read_font
from xlio._binary._styles import styles_xml
from xlio._binary._tokens import BIFF12, ERRORS, Decoder, UnreadError, letters
from xlio._package import _ASCII_LOWER, Package, PackageError, _Guarded, _Inflated
from xlio._quote import quoted, stands_plain

__all__ = ["BinaryPackage"]

_CHUNK = 1 << 16
_CELLS_AT_ONCE = 1024
_LOOKS_KEPT = 4096
_LAST_ROW = 1_048_575
_LAST_COLUMN = 16_383
_MOST_RUNS = 0x7FFF
_WORKBOOK = 0xFFFFFFFF  # the scope of a name that is no sheet's
_PIVOT_CACHES = ("pivot caches", "pivot cache")
_EXP = 0x01  # the token of a formula kept with another cell

_CELL = struct.Struct("<II")
_U32 = struct.Struct("<I")
_F64 = struct.Struct("<d")
_BOX = struct.Struct("<IIII")
_LINK = struct.Struct("<Iii")

_CONTENT = "application/vnd.openxmlformats-officedocument.spreadsheetml."
_WORKBOOK_TYPE = _CONTENT + "sheet.main+xml"
_MACRO_TYPE = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
_TYPES = {
    "worksheet": _CONTENT + "worksheet+xml",
    "chartsheet": _CONTENT + "chartsheet+xml",
    "dialogsheet": _CONTENT + "dialogsheet+xml",
    "xlMacrosheet": "application/vnd.ms-excel.macrosheet+xml",
    "xlIntlMacrosheet": "application/vnd.ms-excel.intlmacrosheet+xml",
    "sharedStrings": _CONTENT + "sharedStrings+xml",
    "styles": _CONTENT + "styles+xml",
    "sheetMetadata": _CONTENT + "sheetMetadata+xml",
    "externalLink": _CONTENT + "externalLink+xml",
    "table": _CONTENT + "table+xml",
    "comments": _CONTENT + "comments+xml",
    "pivotCacheDefinition": _CONTENT + "pivotCacheDefinition+xml",
    "pivotCacheRecords": _CONTENT + "pivotCacheRecords+xml",
    "pivotTable": _CONTENT + "pivotTable+xml",
    "slicerCache": "application/vnd.ms-excel.slicerCache+xml",
    "slicer": "application/vnd.ms-excel.slicer+xml",
}
"""A relationship's kind and its part's content type in an xlsx file, for the parts converted."""
_SHEETS = ("worksheet", "chartsheet", "dialogsheet", "xlMacrosheet", "xlIntlMacrosheet")
# Parts that are binary in an xlsx file as well, and are carried over as they are.
_BINARY_EVERYWHERE = frozenset(
    {"vbaProject", "printerSettings", "attachedToolbars", "oleObject", "package", "customProperty",
     "activeXControlBinary", "image", "control"}
)  # fmt: skip
# Parts nothing is said of: they only say again, for speed, what the sheets say.
_SAID = frozenset({"calcChain", "xlBinaryIndex"})


@dataclass(slots=True)
class _Link:
    """What formulas refer to through a link ("supporting link"): this workbook or another."""

    kind: str  # "self", "same sheet", "add-in" or "book"
    number: int = 0  # of a book: its place among the external references, from 1
    part: str | None = None
    names: list[str] = field(default_factory=list)  # the placeholders behind it


@dataclass(frozen=True, slots=True)
class _Name:
    name: str
    scope: int | None
    flags: int
    tokens: bytes
    extra: bytes
    comment: str | None

    HIDDEN = 0x01
    MACRO = 0x0E  # a function, a VBA procedure or a macro
    BUILT_IN = 0x20
    FUTURE = 0x20000


@dataclass(slots=True)
class _Book:
    """What the workbook part says that other parts need."""

    sheets: list[tuple[str, str, int, str]] = field(default_factory=list)
    """Each sheet's name, state, id and relationship id."""
    names: list[_Name] = field(default_factory=list)
    links: list[_Link] = field(default_factory=list)
    places: bytes = b""  # what a reference's link number leads to, 12 bytes each
    head: str = ""
    links_said: str = ""
    tail: str = ""
    caches: str = ""
    extensions: list[str] = field(default_factory=list)
    date1904: bool = False
    left_out: NotRead = field(default_factory=lambda: NotRead("workbook"))


class _Made(io.RawIOBase):
    """A part's XML as a stream, made while it is read."""

    def __init__(self, pieces: Iterator[str]) -> None:
        self._pieces = pieces
        self._held = memoryview(b"")

    def readable(self) -> bool:
        return True

    def readinto(self, buffer: memoryview) -> int:  # type: ignore[override]
        while not self._held:
            piece = next(self._pieces, None)
            if piece is None:
                return 0
            self._held = memoryview(piece.encode())
        size = min(len(buffer), len(self._held))
        buffer[:size] = self._held[:size]
        self._held = self._held[size:]
        return size


def _box(data: bytes, part: str) -> str:
    """A range's reference: its rows, then its columns, 0-based."""
    first, last, left, right = _BOX.unpack_from(data, 0)
    if not (first <= last <= _LAST_ROW and left <= right <= _LAST_COLUMN):
        raise PackageError(f"{part}: a range off the sheet")
    start = f"{letters(left)}{first + 1}"
    return start if (first, left) == (last, right) else f"{start}:{letters(right)}{last + 1}"


def _short_number(raw: int) -> float:
    """A number kept in 32 bits (``RkNumber``)."""
    if raw & 2:
        value = float((raw >> 2) - (1 << 30) if raw & 0x80000000 else raw >> 2)
    else:
        value = _F64.unpack(b"\0\0\0\0" + _U32.pack(raw & 0xFFFFFFFC))[0]
    return value / 100 if raw & 1 else value


class BinaryPackage(Package):
    """An ``.xlsb`` package that gives its binary parts as an xlsx file's."""

    format: ClassVar[Literal["xlsx", "xlsb"]] = "xlsb"

    def __init__(self, package: Package, workbook: str) -> None:
        """``package`` as opened, its workbook part ``workbook``; it is this one's from here on."""
        self.limits = package.limits
        self._zip = package._zip
        self._total = package._total
        self._reached = package._reached
        self._folded = package._folded
        self.names = package.names
        self._workbook = workbook
        self._sizes: dict[str, int] = {}
        self._made: dict[str, Callable[[], Iterator[str]]] = {}
        self._made_from: dict[str, str] = {}  # a binary part's name -> the name of what it became
        self._kinds: dict[str, str] = {}  # a binary part's name -> its content type as converted
        related = super().relationships(workbook)
        self._related = related
        main = self._convert(workbook, _WORKBOOK_TYPE, self._workbook_xml)
        if any(kind.endswith("/vbaProject") for kind, _, _ in related.values()):
            self._kinds[workbook] = _MACRO_TYPE
        for kind, target, external in related.values():
            name = kind.rpartition("/")[2]
            if external or name not in _TYPES or not self._is_binary(target):
                continue
            if target in self._made_from:
                continue
            make: Callable[[], Iterator[str]]
            if name in _SHEETS:
                make = functools.partial(self._sheet_xml, target, name)
            elif name == "sharedStrings":
                make = functools.partial(self._strings_xml, target)
            elif name == "styles":
                make = functools.partial(self._styles_xml, target)
            elif name == "externalLink":
                make = functools.partial(self._link_xml, target)
            elif name == "sheetMetadata":
                make = functools.partial(self._metadata_xml, target)
            elif name == "slicerCache":
                make = functools.partial(self._slicer_cache_xml, target)
            elif name == "pivotCacheDefinition":
                make = functools.partial(self._cache_xml, target)
            else:
                continue
            self._convert(target, _TYPES[name], make)
            if name == "pivotCacheDefinition":
                self._records_beside(target)
            if name in _SHEETS or name == "externalLink":
                self._relate(target, functools.partial(self._sheet_related, target))
            if name in _SHEETS:
                self._beside(target)
        self._relate(workbook, lambda: self._kept(related))
        self._convert("[Content_Types].xml", "", self._types_xml, "[Content_Types].xml")
        self._convert(
            "_rels/.rels", "", lambda: self._relationships_xml("", self._roots()), "_rels/.rels"
        )
        assert main in self._made
        self._order = [
            self._made_from.get(n, n) for n in package.order() if n not in self._gone
        ] + [n for n in self._made if n not in set(self._made_from.values())]
        self.names = frozenset(self._order)
        folded: dict[str, list[str]] = {}
        for stored in self.names:
            folded.setdefault(stored.translate(_ASCII_LOWER), []).append(stored)
        self._folded = {k: v[0] for k, v in folded.items() if len(v) == 1}
        self._source = package
        self._book  # noqa: B018 - a damaged workbook part is refused on opening, as an xlsx file's is

    # The package ------------------------------------------------------------------------------

    @functools.cached_property
    def _gone(self) -> set[str]:
        """The relationship parts of converted parts, which come under their new names."""
        return {_rels(part) for part in self._made_from} - {"_rels/.rels"}

    def _is_binary(self, part: str) -> bool:
        return part in self.names and part.lower().endswith(".bin")

    def _convert(
        self, part: str, kind: str, make: Callable[[], Iterator[str]], name: str | None = None
    ) -> str:
        """Give ``part`` as what ``make`` writes, under an xlsx file's name for it."""
        if name is None:
            stem = part[:-4]
            name = stem + ".xml"
            while name in self.names or name in self._made:
                stem += "_"
                name = stem + ".xml"
        self._made[name] = make
        self._made_from[part] = name
        if kind:
            self._kinds[part] = kind
        return name

    def _beside(self, sheet: str) -> None:
        """Give the binary parts beside a sheet: its tables, notes, pivot tables and slicers."""
        for kind, target, external in super().relationships(sheet).values():
            name = kind.rpartition("/")[2]
            if external or target in self._made_from or not self._is_binary(target):
                continue
            if name == "table":
                make = functools.partial(self._table_xml, target, sheet)
            elif name == "comments":
                make = functools.partial(self._comments_xml, target)
            elif name == "pivotTable":
                make = functools.partial(self._pivot_xml, target)
            elif name == "slicer":
                make = functools.partial(self._slicers_xml, target)
            else:
                continue
            self._convert(target, _TYPES[name], make)
            if name in ("pivotTable", "table"):
                self._relate(target, functools.partial(self._sheet_related, target))

    def _records_beside(self, cache: str) -> None:
        """Give a pivot cache's records, whose form its definition says."""
        for kind, target, external in super().relationships(cache).values():
            name = kind.rpartition("/")[2]
            if name != "pivotCacheRecords" or external or not self._is_binary(target):
                continue
            if target not in self._made_from:
                make = functools.partial(self._cache_records_xml, target, cache)
                self._convert(target, _TYPES[name], make)
        self._relate(cache, functools.partial(self._sheet_related, cache))

    def _relate(self, part: str, related: Callable[[], dict[str, tuple[str, str, bool]]]) -> None:
        name = self._made_from[part]
        folder = posixpath.dirname(name)
        self._made[_rels(name)] = lambda: self._relationships_xml(folder, related())

    def order(self) -> list[str]:
        return list(self._order)

    def part(self, name: str, *, xml: bool = True) -> io.BufferedReader:
        name = self.name(name)
        make = self._made.get(name)
        if make is None or not xml:
            return super().part(name, xml=xml)  # type: ignore[return-value]
        return io.BufferedReader(_Guarded(_Made(make()), name, self), _CHUNK)

    def entry(self, name: str) -> tuple[object, ...] | None:
        return None if self.name(name) in self._made else super().entry(name)

    def size(self, name: str) -> int:
        name = self.name(name)
        if name not in self._made:
            return super().size(name)
        if name not in self._sizes:
            with self.part(name) as f:
                size = 0
                while chunk := f.read(_CHUNK):
                    size += len(chunk)
            self._sizes[name] = size
        return self._sizes[name]

    def _records(self, part: str) -> Iterator[tuple[int, bytes]]:
        """A binary part's records, counted against the limits as they are read."""
        raw = self._source_part(part)
        with raw as f:
            yield from records(f, part)

    def _source_part(self, part: str) -> io.BufferedReader:
        """The binary part as stored, which :attr:`names` no longer lists."""
        info = self._zip.getinfo(part)
        fp = self._zip.fp
        if fp is None:
            raise ValueError("the workbook is closed")
        return io.BufferedReader(_Guarded(_Inflated(fp, info), part, self, xml=False), _CHUNK)

    def _kept(
        self, related: dict[str, tuple[str, str, bool]], left_out: NotRead | None = None
    ) -> dict[str, tuple[str, str, bool]]:
        """The relationships that still lead to a part an xlsx file could hold.

        One to a binary part that is not converted is left out, and said so in ``left_out``.
        """
        out = {}
        for rid, (kind, target, external) in related.items():
            name = kind.rpartition("/")[2]
            if external or target in self._made_from or name in _BINARY_EVERYWHERE:
                out[rid] = (kind, self._made_from.get(target, target), external)
            elif not target.lower().endswith(".bin"):
                out[rid] = (kind, target, external)
            elif left_out is not None and name not in _SAID:
                left_out.add(name)
        return out

    def _roots(self) -> dict[str, tuple[str, str, bool]]:
        return self._kept(self._root_related)

    @functools.cached_property
    def _root_related(self) -> dict[str, tuple[str, str, bool]]:
        return self._stored_related("")

    def _stored_related(self, part: str) -> dict[str, tuple[str, str, bool]]:
        """A part's relationships as the file stores them."""
        return self._source.relationships(part)

    def _sheet_related(self, part: str) -> dict[str, tuple[str, str, bool]]:
        return self._kept(self._stored_related(part))

    def _relationships_xml(
        self, folder: str, related: dict[str, tuple[str, str, bool]]
    ) -> Iterator[str]:
        yield f'{HEAD}<Relationships xmlns="{ns.PACKAGE_RELATIONSHIPS}">'
        for rid, (kind, target, external) in related.items():
            shown = target if external else posixpath.relpath("/" + target, "/" + folder)
            mode = ' TargetMode="External"' if external else ""
            yield (
                f'<Relationship Id="{attribute(rid)}" Type="{attribute(kind)}" '
                f'Target="{attribute(shown)}"{mode}/>'
            )
        yield "</Relationships>"

    def _types_xml(self) -> Iterator[str]:
        yield f'{HEAD}<Types xmlns="{ns.CONTENT_TYPES}">'
        yield '<Default Extension="xml" ContentType="application/xml"/>'
        converted = {part.lower() for part in self._kinds}
        for element in self._source.xml("[Content_Types].xml"):
            kind = attribute(element.get("ContentType", ""))
            extension, part = element.get("Extension"), element.get("PartName")
            if extension is not None and extension.lower() != "xml":
                yield f'<Default Extension="{attribute(extension)}" ContentType="{kind}"/>'
            elif part is not None and part.lstrip("/").lower() not in converted:
                yield f'<Override PartName="{attribute(part)}" ContentType="{kind}"/>'
        for part, kind in self._kinds.items():
            name = attribute("/" + self._made_from[part])
            yield f'<Override PartName="{name}" ContentType="{kind}"/>'
        yield "</Types>"

    # The workbook -----------------------------------------------------------------------------

    @functools.cached_property
    def _book(self) -> _Book:
        part = self._workbook
        book = _Book()
        out = book.left_out
        blocks, single, silent = kinds("workbook")
        head: list[str] = []
        caches: list[str] = []
        books = 0
        ended = viewing = protected = shared = later = extended = False
        lists = Lists()
        listed = BookLists(part, out, lists)
        inside: tuple[int, int, int] | None = None  # a block left out: its first and last, depth
        try:
            for kind, data in self._records(part):
                if inside is not None:
                    inside = within(inside, kind)
                elif kind == 156:
                    f = Fields(data, part)
                    state, number = f.u32(), f.u32()
                    rid = f.text()
                    name = limited(f.text(), part, "a sheet's name")
                    states = ("visible", "hidden", "veryHidden")
                    book.sheets.append((name, states[min(state, 2)], number, rid))
                elif kind == 39:
                    book.names.append(_defined_name(data, part))
                elif kind == 128:
                    head.append(_file_version(data, part))
                elif kind == 153:
                    book.date1904 = bool(Fields(data, part).u32() & 1)
                    head.append(_workbook_properties(data, part))
                elif kind in (534, 677):
                    if not protected:  # the older form comes after the newer, and says less
                        head.append(book_protection(kind, data, part))
                    protected = kind == 677
                elif kind in (135, 136):
                    if (kind == 135) == viewing:
                        raise PackageError(f"{part}: a list of windows out of place")
                    viewing = kind == 135
                    head.append("<bookViews>" if viewing else "</bookViews>")
                elif kind == 158 and viewing:
                    head.append(book_view(data, part))
                elif kind in (548, 676):
                    head.append(file_sharing(kind, data, part) if not shared else "")
                    shared = kind == 676
                elif kind == 549:
                    # by the specification, not captured: the range an embedded workbook shows
                    book.tail += f'<oleSize ref="{_box(data, part)}"/>'
                elif later:
                    later = False
                    if kind not in BookLists.EXTENSIONS:
                        inside = extension(kind, out)
                    else:
                        extended = True
                        book.extensions.append(listed.take(kind, data))
                elif kind == 36 and extended:
                    extended = False
                    if listed.open:
                        book.extensions.append(listed.take(kind, data))
                elif kind in BookLists.KINDS:
                    if extended or listed.open in _PIVOT_CACHES or kind == 384:
                        (book.extensions if extended else caches).append(listed.take(kind, data))
                    else:
                        raise PackageError(f"{part}: a record of type {kind} out of its place")
                elif kind == 35:
                    later = True
                elif kind == 157:
                    book.tail += _calculation(data, part)
                elif kind == 357:
                    book.links.append(_Link("self"))
                elif kind == 358:
                    book.links.append(_Link("same sheet"))
                # by the specification, not captured: the functions of an add-in
                elif kind == 667:
                    book.links.append(_Link("add-in"))
                elif kind == 355:
                    books += 1
                    target = self._related.get(Fields(data, part).text())
                    book.links.append(_Link("book", books, target[1] if target else None))
                    rid = attribute(Fields(data, part).text())
                    book.links_said += f'<externalReference r:id="{rid}"/>'
                elif kind == 361:
                    if not book.links:
                        raise PackageError(f"{part}: a name behind no link")
                    name = limited(Fields(data, part).text(), part, "a name")
                    book.links[-1].names.append(name)
                elif kind == 362:
                    count = Fields(data, part).u32()
                    if 4 + count * _LINK.size > len(data):
                        raise Fields(data, part).short()
                    book.places = data[4 : 4 + count * _LINK.size]
                elif kind == 132:
                    ended = True
                elif kind in blocks:
                    inside = opened(blocks, kind, out)
                elif kind in single:
                    out.add(single[kind])
                elif kind not in silent:
                    out.add("record")
        except (struct.error, IndexError):
            raise PackageError(f"{part}: a record shorter than its fields") from None
        if not ended or viewing or later or extended or listed.open or inside is not None:
            raise PackageError(f"{part}: the part ends before the workbook does")
        book.head = "".join(head)
        book.caches = "".join(caches)
        book.extensions.append(lists.leave())
        self._kept(self._related, out)
        return book

    def _workbook_xml(self) -> Iterator[str]:
        book = self._book
        left_out = NotRead("workbook")
        left_out.include(book.left_out)
        yield f"{HEAD}<workbook {NAMESPACES}>{book.head}<sheets>"
        for name, state, number, rid in book.sheets:
            hidden = f' state="{state}"' if state != "visible" else ""
            yield (
                f'<sheet name="{attribute(name)}" sheetId="{number}"{hidden} '
                f'r:id="{attribute(rid)}"/>'
            )
        yield "</sheets>"
        if book.links_said:
            yield f"<externalReferences>{book.links_said}</externalReferences>"
        opened = False
        for defined in book.names:
            if defined.flags & _Name.FUTURE or defined.name.startswith("_xlfn."):
                continue  # how the format calls a function newer than it: no name of the workbook
            if not defined.tokens and not defined.flags & _Name.MACRO:
                continue  # a table's name, which stands here too (capture binary_twins)
            if defined.flags & _Name.MACRO:
                left_out.add("definedNames/definedName")
            try:
                text = ""
                if defined.tokens:
                    text = self._decoder.text(
                        defined.tokens, defined.extra, sheet=defined.scope, elsewhere=(0, 0)
                    )
            except UnreadError:
                left_out.add("definedNames/definedName")
                continue
            if not opened:
                yield "<definedNames>"
                opened = True
            yield _name_xml(defined, text)
        yield ("</definedNames>" if opened else "") + book.tail + book.caches
        yield "".join(book.extensions) + left_out.xml() + "</workbook>"

    @functools.cached_property
    def _decoder(self) -> Decoder:
        return Decoder(BIFF12, _Names(self))

    # Strings ----------------------------------------------------------------------------------

    def _strings_xml(self, part: str) -> Iterator[str]:
        yield f"{HEAD}<sst {NAMESPACES}>"
        ended = False
        inside = False
        out: list[str] = []
        for kind, data in self._records(part):
            if inside:
                inside = kind != 36
            elif kind == 19:
                out.append(f"<si>{self._string(Fields(data, part))}</si>")
                if len(out) >= _CELLS_AT_ONCE:
                    yield "".join(out)
                    out.clear()
            elif kind == 160:
                ended = True
            elif kind == 35:
                inside = True
        if not ended:
            raise PackageError(f"{part}: the part ends before the strings do")
        yield "".join(out) + "</sst>"

    def _string(self, f: Fields) -> str:
        """A string's elements: its text, or its runs, and its phonetic guides."""
        flags = f.u8()
        data = f.wide() or b""
        if not flags & 3:
            text = utf16(data)
            return f"<t{preserved(text)}>{escaped(text)}</t>"
        out: list[str] = []
        runs = self._runs(f, len(data) // 2) if flags & 1 else []
        if runs:
            if runs[0][0]:
                runs.insert(0, (0, None))
            for (start, font), end in zip(
                runs, [r[0] for r in runs[1:]] + [len(data) // 2], strict=True
            ):
                text = utf16(data[2 * start : 2 * end])
                look = "" if font is None else f"<rPr>{self._run_font(font)}</rPr>"
                out.append(f"<r>{look}<t{preserved(text)}>{escaped(text)}</t></r>")
        else:
            text = utf16(data)
            out.append(f"<t{preserved(text)}>{escaped(text)}</t>")
        if flags & 2:
            out.append(self._phonetics(f, len(data) // 2))
        return "".join(out)

    def _runs(self, f: Fields, length: int) -> list[tuple[int, int | None]]:
        """Where each run of a string starts, and its font."""
        count = f.u32()
        if count > _MOST_RUNS:
            raise PackageError(f"{f.part}: a string of {count} runs")
        out: list[tuple[int, int | None]] = []
        for start, font in struct.iter_unpack("<HH", f.take(4 * count)):
            if start > length or (out and start <= out[-1][0]):
                raise PackageError(f"{f.part}: a string's runs out of order")
            out.append((start, font))
        return out

    def _phonetics(self, f: Fields, length: int) -> str:
        """The phonetic guides of a string of ``length`` characters."""
        data = f.wide() or b""
        count = f.u32()
        if count > _MOST_RUNS:
            raise PackageError(f"{f.part}: a string of {count} phonetic runs")
        # where a run's text starts, and the characters it is over; the font and the look come once,
        # after them all, not with each as [MS-XLSB] 2.5.103 has them (capture binary_twins)
        runs = list(struct.iter_unpack("<HHH", f.take(6 * count)))
        if not data:
            return ""
        if not runs:  # one guide over the whole string (capture binary_twins)
            runs = [(0, 0, length)]
        out = []
        ends = [r[0] for r in runs[1:]] + [len(data) // 2]
        for (start, base, over), end in zip(runs, ends, strict=True):
            if end < start:
                raise PackageError(f"{f.part}: a string's phonetic runs out of order")
            text = utf16(data[2 * start : 2 * end])
            shown = f"<t{preserved(text)}>{escaped(text)}</t>"
            out.append(f'<rPh sb="{base}" eb="{base + over}">{shown}</rPh>')
        font, look = f.u16(), f.u16()
        kinds = ("halfwidthKatakana", "fullwidthKatakana", "Hiragana", "noConversion")
        places = ("noControl", "left", "center", "distributed")
        shown = f' type="{kinds[look & 3]}"' if look & 3 != 1 else ""
        shown += f' alignment="{places[look >> 2 & 3]}"' if look >> 2 & 3 != 1 else ""
        out.append(f'<phoneticPr fontId="{font}"{shown}/>')
        return "".join(out)

    @functools.cached_property
    def _fonts(self) -> list[Font]:
        """The styles' fonts, which a string's runs name by number."""
        for kind, target, external in self._related.values():
            if kind.endswith("/styles") and not external and self._zip_has(target):
                return [read_font(d, target) for k, d in self._records(target) if k == 43]
        return []

    def _zip_has(self, part: str) -> bool:
        return part in self._source.names and part.lower().endswith(".bin")

    @functools.cached_property
    def _run_fonts(self) -> dict[int, str]:
        return {}

    def _run_font(self, number: int) -> str:
        found = self._run_fonts.get(number)
        if found is None:
            if number >= len(self._fonts):
                raise PackageError(f"a string in font {number}, which there is not")
            found = self._run_fonts[number] = self._fonts[number].xml("rFont")
        return found

    def _link_xml(self, part: str) -> Iterator[str]:
        return link_xml(self._records(part), part)

    def _comments_xml(self, part: str) -> Iterator[str]:
        return comments_xml(self._records(part), part, self._string)

    def _table_xml(self, part: str, sheet: str) -> Iterator[str]:
        place = self._positions.get(sheet)

        def text_of(tokens: bytes, extra: bytes, base: tuple[int, int]) -> str:
            return self._decoder.text(tokens, extra, sheet=place, base=base)

        left_out = NotRead("table")
        self._kept(self._stored_related(part), left_out)
        return table_xml(self._records(part), part, text_of, left_out)

    def _cache_xml(self, part: str) -> Iterator[str]:
        def formula(tokens: bytes, extra: bytes, names: Sequence[Name]) -> str:
            return Decoder(BIFF12, _PivotNames(self, names)).text(tokens, extra)

        return self._whole(
            cache_xml(lambda: self._records(part), part, formula, date1904=self._book.date1904),
            part,
        )

    def _cache_records_xml(self, part: str, cache: str) -> Iterator[str]:
        def made() -> Iterator[str]:
            yield from records_xml(self._records(part), part, self._forms(cache))

        return self._whole(made(), part)

    def _forms(self, cache: str) -> list[int]:
        """How a cache's records hold each field's value."""
        return field_forms(self._records(cache), cache)

    def _pivot_xml(self, part: str) -> Iterator[str]:
        return self._whole(pivot_xml(self._records(part), part), part)

    def _slicer_cache_xml(self, part: str) -> Iterator[str]:
        return self._whole(slicer_cache_xml(self._records(part), part), part)

    def _slicers_xml(self, part: str) -> Iterator[str]:
        return self._whole(slicers_xml(self._records(part), part), part)

    def _whole(self, pieces: Iterator[str], part: str) -> Iterator[str]:
        """``pieces``, a record shorter than its fields refused."""
        try:
            yield from pieces
        except (struct.error, IndexError):
            raise PackageError(f"{part}: a record shorter than its fields") from None

    def _styles_xml(self, part: str) -> Iterator[str]:
        return styles_xml(self._records(part), part)

    # Metadata ---------------------------------------------------------------------------------

    def _metadata_xml(self, part: str) -> Iterator[str]:
        """What cells say beside their value: a dynamic array's formula, a rich value."""
        out = NotRead("metadata")
        blocks, _, silent = kinds("metadata")
        xda = "http://schemas.microsoft.com/office/spreadsheetml/2017/dynamicarray"
        xlrd = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"
        yield f'{HEAD}<metadata {NAMESPACES} xmlns:xda="{xda}" xmlns:xlrd="{xlrd}"><metadataTypes>'
        types_open, future, block = True, False, ""
        ended = False
        inside: tuple[int, int, int] | None = None
        for kind, data in self._records(part):
            if inside is not None:
                inside = within(inside, kind)
            elif kind == 335:
                if not types_open:
                    raise PackageError(f"{part}: a type of metadata after the types")
                f = Fields(data, part, 8)
                yield f'<metadataType name="{attribute(f.text())}"/>'
            elif kind in (337, 339):
                if future or block:
                    raise PackageError(f"{part}: a list of metadata inside another")
                if types_open:
                    yield "</metadataTypes>"
                    types_open = False
                f = Fields(data, part, 4)
                if kind == 339:
                    yield f'<futureMetadata name="{attribute(f.text())}">'
                    future = True
                else:
                    block = "cellMetadata" if f.u32() else "valueMetadata"
                    yield f"<{block}>"
            elif kind == 340 and future:
                yield "</futureMetadata>"
                future = False
            elif kind == 338 and block:
                yield f"</{block}>"
                block = ""
            elif kind == 52 and future:
                yield "<bk><extLst>"
                block = "bk"
            elif kind == 53 and block == "bk":
                yield "</extLst></bk>"
                block = ""
            elif kind == 4097 and block == "bk":
                # Excel writes what these two pairs of records say in the closing one (capture
                # binary_twins); [MS-XLSB] 2.4.60 and 2.4.195 describe the opening one so
                flags = Fields(data, part).u16()
                yield (
                    f'<ext><xda:dynamicArrayProperties fDynamic="{flags & 1}" '
                    f'fCollapsed="{flags >> 1 & 1}"/></ext>'
                )
            elif kind == 5003 and block == "bk":
                yield f'<ext><xlrd:rvb i="{Fields(data, part, 4).u32()}"/></ext>'
            elif kind in (35, 36, 4096, 5002):
                continue
            elif kind == 51 and block and block != "bk":
                f = Fields(data, part)
                count = f.u32()
                pairs = struct.iter_unpack("<II", f.take(8 * count))
                yield "<bk>" + "".join(f'<rc t="{t}" v="{v}"/>' for t, v in pairs) + "</bk>"
            elif kind == 333:
                ended = True
            elif kind in blocks:
                inside = opened(blocks, kind, out)
            elif kind not in silent:
                out.add("record")
        if not ended or future or block or inside is not None:
            raise PackageError(f"{part}: the part ends before the metadata does")
        yield ("</metadataTypes>" if types_open else "") + out.xml() + "</metadata>"

    # Sheets -----------------------------------------------------------------------------------

    @functools.cached_property
    def _positions(self) -> dict[str, int]:
        """Each sheet part's place among the workbook's sheets."""
        out: dict[str, int] = {}
        for k, (_, _, _, rid) in enumerate(self._book.sheets):
            if rid in self._related:
                out.setdefault(self._related[rid][1], k)
        return out

    def _sheet_xml(self, part: str, sheet_kind: str) -> Iterator[str]:
        out = NotRead("worksheet")
        self._kept(self._stored_related(part), out)
        root = "worksheet" if "acro" in sheet_kind else sheet_kind
        spaces = NAMESPACES
        if "acro" in sheet_kind:
            root = "xm:macrosheet"
            spaces += f' xmlns:xm="{ns.XM}"'
        yield f"{HEAD}<{root} {spaces}>"
        try:
            yield from self._sheet_body(part, out, chart=sheet_kind == "chartsheet")
        except (struct.error, IndexError):
            raise PackageError(f"{part}: a record shorter than its fields") from None
        yield f"{out.xml()}</{root}>"

    def _sheet_body(self, part: str, out: NotRead, *, chart: bool) -> Iterator[str]:
        blocks, single, silent = kinds("worksheet")
        text_of = self._decoder.text
        sheet = self._positions.get(part)
        lists = Lists()
        layout = Layout(part, out, lists, chart)
        laid_out = Layout.KINDS

        def written(tokens: bytes, extra: bytes, base: tuple[int, int]) -> str:
            return text_of(tokens, extra, sheet=sheet, base=base, elsewhere=base)

        rules = Rules(part, out, written, lists)
        ruled = Rules.KINDS
        filters = Filters(part, out)
        filtering = Filters.KINDS
        listed = SheetLists(part, out, lists)
        listing = SheetLists.KINDS
        selected = Selection(part, out)
        selecting = Selection.KINDS
        later = False  # the record before announced one of a later version of the format
        extended = 0  # how many of the blocks so announced are open, of those that are read
        looks: dict[bytes, str] = {}  # a row's bytes -> its attributes
        columns: dict[int, str] = {}
        cells: list[str] = []
        add = cells.append
        stage = 0  # 0 before the cells, 1 among them, 2 after
        row = -1
        shown = ""  # the row's number, from 1
        merging = ended = False
        metadata = ""  # what the next cell says of its metadata
        inside: tuple[int, int, int] | None = None
        # The cell read last waits for the record after it, which may hold its formula: its tag,
        # its formula, its value; and, for a formula kept with another cell, that cell and its own.
        tag = formula = value = ""
        kept: tuple[int, int] | None = None
        own = (0, 0)
        always = ""  # what the cell's formula says of being calculated on every pass
        # where a formula is kept -> the number of a shared one, None for an array's, -1 for one
        # that is not read
        anchors: dict[tuple[int, int], int | None] = {}
        shared = 0
        waiting: tuple[tuple[int, int], str] | None = None  # a data table before its first cell

        def finish() -> None:
            """Write the cell that waits."""
            nonlocal tag, formula, kept
            if kept is not None:
                try:
                    number = anchors[kept]
                except KeyError:
                    raise PackageError(
                        f"{part}: a formula kept with a cell that holds none"
                    ) from None
                if number == -1:
                    out.add_cell("sheetData/row/c/f", *own)
                elif number is not None:
                    formula = f'<f t="shared"{always} si="{number}"/>'
                kept = None
            add(f"{tag}{formula}{value}")
            tag = formula = ""

        for kind, data in self._records(part):
            if inside is not None:
                counted(inside, kind, out)
                inside = within(inside, kind)
                continue
            if later:
                later = False
                if kind not in Rules.EXTENSIONS and kind not in SheetLists.EXTENSIONS:
                    inside = extension(kind, out)
                    continue
                extended += 1
            if kind <= 11 or kind == 62:
                if stage != 1:
                    raise PackageError(f"{part}: a cell outside the sheet's cells")
                if tag:
                    finish()
                if kind == 0:
                    if row >= 0:
                        add("</row>")
                    row = _U32.unpack_from(data, 0)[0]
                    if row > _LAST_ROW:
                        raise PackageError(f"{part}: row {row + 1} is off the sheet")
                    shown = str(row + 1)
                    look = looks.get(data[4:13])
                    if look is None:
                        if len(looks) >= _LOOKS_KEPT:
                            looks.clear()
                        look = looks[data[4:13]] = row_look(data, layout.usual)
                    add(f'<row r="{shown}"{look}>')
                    if len(cells) >= _CELLS_AT_ONCE:
                        yield "".join(cells)
                        cells.clear()
                    continue
                if row < 0:
                    raise PackageError(f"{part}: a cell in no row")
                column, style = _CELL.unpack_from(data, 0)
                name = columns.get(column)
                if name is None:
                    if column > _LAST_COLUMN:
                        raise PackageError(f"{part}: column {column + 1} is off the sheet")
                    name = columns[column] = letters(column)
                tag = f'<c r="{name}{shown}"'
                if waiting is not None:
                    if waiting[0] != (row, column):
                        raise PackageError(f"{part}: a data table before another's cell")
                    formula, waiting = waiting[1], None
                if style:
                    if style & 0xFFFFFF:
                        tag += f' s="{style & 0xFFFFFF}"'
                    if style & 0x1000000:
                        tag += ' ph="1"'
                if metadata:
                    tag += metadata
                    metadata = ""
                if kind == 7:
                    tag += ' t="s">'
                    value = f"<v>{_U32.unpack_from(data, 8)[0]}</v></c>"
                elif kind == 5:
                    tag += ">"
                    value = f"<v>{double(_F64.unpack_from(data, 8)[0], part)}</v></c>"
                elif kind == 2:
                    tag += ">"
                    value = (
                        f"<v>{double(_short_number(_U32.unpack_from(data, 8)[0]), part)}</v></c>"
                    )
                elif kind == 1:
                    tag += ">"
                    value = "</c>"
                # by the specification, not captured: texts kept in their cell
                elif kind in (6, 62):
                    tag += ' t="inlineStr">'
                    f = Fields(data, part, 8)
                    if kind == 62:
                        value = f"<is>{self._string(f)}</is></c>"
                    else:
                        text = f.text()
                        value = f"<is><t{preserved(text)}>{escaped(text)}</t></is></c>"
                else:
                    f = Fields(data, part, 8)
                    if kind in (4, 10):
                        tag += ' t="b">'
                        value = f"<v>{1 if f.u8() else 0}</v></c>"
                    elif kind in (3, 11):
                        code = f.u8()
                        if code not in ERRORS:
                            raise PackageError(f"{part}: a cell holds error {code}")
                        tag += ' t="e">'
                        value = f"<v>{ERRORS[code]}</v></c>"
                    elif kind == 9:
                        tag += ">"
                        value = f"<v>{double(f.f64(), part)}</v></c>"
                    else:
                        text = f.text()
                        tag += ' t="str">'
                        value = f"<v{preserved(text)}>{escaped(text)}</v></c>"
                    if kind >= 8:
                        always = ' ca="1"' if f.u16() & 2 else ""  # the cell's own
                        tokens, extra = f.formula()
                        if tokens[:1] == b"\x01":
                            kept = _U32.unpack_from(tokens, 1)[0], _U32.unpack_from(extra, 0)[0]
                            own = row, column
                        else:
                            try:
                                text = text_of(tokens, extra, sheet=sheet)
                                formula = f"<f{always}{preserved(text)}>{escaped(text)}</f>"
                            except UnreadError:
                                out.add_cell("sheetData/row/c/f", row, column)
            elif kind in (37, 38, 1024):  # what comes before each row
                continue
            elif kind in (426, 427):
                if kept is None:
                    raise PackageError(f"{part}: a formula for several cells after none of them")
                where = _box(data, part)
                f = Fields(data, part, 16)
                whole = ' aca="1"' if kind == 426 and f.u8() & 1 else ""
                tokens, extra = f.formula()
                try:
                    if kind == 426:
                        text = text_of(tokens, extra, sheet=sheet)
                        form = f't="array" ref="{where}"{whole}{always}'
                        anchors[own] = None
                    else:
                        text = text_of(tokens, extra, sheet=sheet, base=own)
                        form = f't="shared" ref="{where}"{always} si="{shared}"'
                        anchors[own] = shared
                        shared += 1
                    formula = f"<f {form}{preserved(text)}>{escaped(text)}</f>"
                except UnreadError:
                    out.add_cell("sheetData/row/c/f", *own)
                    anchors[own] = -1
                kept = None
            elif kind == 428:
                # Excel writes it before the table's first cell (capture binary_twins)
                corner = _BOX.unpack_from(data, 0)[0], _BOX.unpack_from(data, 0)[2]
                table = _data_table(data, part)
                if tag and (row, column) == corner:
                    formula, kept = table, None
                elif stage == 1 and waiting is None:
                    waiting = corner, table
                else:
                    raise PackageError(f"{part}: a data table out of its place")
            elif kind in (49, 50):
                number = _U32.unpack_from(data, 0)[0]
                metadata += f' {"cm" if kind == 49 else "vm"}="{number}"'
                if len(metadata) > LONGEST_NAME:
                    raise PackageError(f"{part}: a cell with its metadata given again")
            elif kind == 145:
                if stage or layout.open:
                    raise PackageError(f"{part}: a second list of cells, or one inside a list")
                stage = 1
                yield "<sheetData>"
            elif kind == 146:
                if stage != 1:
                    raise PackageError(f"{part}: the cells end before they start")
                if tag:
                    finish()
                if waiting is not None:
                    raise PackageError(f"{part}: a data table before no cell")
                stage = 2
                yield "".join(cells) + ("</row>" if row >= 0 else "") + "</sheetData>"
                cells.clear()
            elif kind == 176:
                if not merging:
                    raise PackageError(f"{part}: a merged range outside the list of them")
                add(f'<mergeCell ref="{_box(data, part)}"/>')
                if len(cells) >= _CELLS_AT_ONCE:
                    yield "".join(cells)
                    cells.clear()
            elif kind == 177:
                if stage != 2 or merging or layout.open or rules.open or filters.open:
                    raise PackageError(f"{part}: a list of merged ranges out of place")
                merging = True
                add(lists.leave() + "<mergeCells>")
            elif kind == 178 and merging:
                yield "".join(cells) + "</mergeCells>"
                cells.clear()
                merging = False
            elif kind == 148:
                if not stage:
                    yield f'<dimension ref="{_box(data, part)}"/>'
            elif kind == 130:
                ended = True
                yield lists.leave()
            elif kind == 35 and stage == 2:
                later = True
                listed.later = data[1:2] > b"\x0e"  # the version of Excel it came with, 14
            elif kind == 36 and extended:
                extended -= 1
            elif kind in laid_out:
                if (
                    merging
                    or rules.open
                    or filters.open
                    or listed.open
                    or selected.open
                    or stage == 1
                    or (stage and kind in Layout.HEAD)
                ):
                    raise PackageError(f"{part}: a record of type {kind} out of its place")
                yield layout.take(kind, data)
            elif kind in ruled:
                if merging or layout.open or filters.open or listed.open or stage != 2:
                    raise PackageError(f"{part}: a record of type {kind} out of its place")
                yield rules.take(kind, data)
            elif kind in filtering:
                if merging or layout.open or rules.open or listed.open or stage != 2:
                    raise PackageError(f"{part}: a record of type {kind} out of its place")
                yield lists.leave() + filters.take(kind, data)
            elif kind in listing:
                if not extended or merging or layout.open or rules.open or filters.open:
                    raise PackageError(f"{part}: a record of type {kind} out of its place")
                yield listed.take(kind, data)
            elif kind in selecting:
                if layout.open != "sheetView":
                    raise PackageError(f"{part}: a record of type {kind} out of its place")
                yield selected.take(kind, data)
            elif kind in blocks:
                inside = opened(blocks, kind, out)
            elif kind in single:
                out.add(single[kind])
            elif kind not in silent:
                out.add("record")
        if (
            not ended
            or stage == 1
            or merging
            or layout.open
            or rules.open
            or filters.open
            or listed.open
            or selected.open
            or later
            or inside is not None
        ):
            raise PackageError(f"{part}: the part ends before the sheet does")


def _rels(part: str) -> str:
    folder, base = posixpath.split(part)
    return posixpath.join(folder, "_rels", f"{base}.rels")


def _defined_name(data: bytes, part: str) -> _Name:
    f = Fields(data, part)
    flags = f.u32()
    f.skip(1)  # a macro's shortcut key
    scope = f.u32()
    name = limited(f.text(), part, "a defined name")
    tokens, extra = f.formula()
    comment = f.wide()
    if flags & _Name.BUILT_IN and not name.startswith("_xlnm."):
        name = "_xlnm." + name
    return _Name(
        name, None if scope == _WORKBOOK else scope, flags, tokens, extra,
        None if comment is None else utf16(comment),
    )  # fmt: skip


def _name_xml(name: _Name, text: str) -> str:
    out = f'<definedName name="{attribute(name.name)}"'
    if name.comment:
        out += f' comment="{attribute(name.comment)}"'
    if name.scope is not None:
        out += f' localSheetId="{name.scope}"'
    if name.flags & _Name.HIDDEN:
        out += ' hidden="1"'
    return f"{out}>{escaped(text)}</definedName>"


def _file_version(data: bytes, part: str) -> str:
    f = Fields(data, part, 16)
    out = "<fileVersion"
    for name in ("appName", "lastEdited", "lowestEdited", "rupBuild"):
        text = f.text()
        if text:
            out += f' {name}="{attribute(text)}"'
    return out + "/>"


def _workbook_properties(data: bytes, part: str) -> str:
    f = Fields(data, part)
    flags, theme = f.u32(), f.u32()
    code_name = f.text()
    out = "<workbookPr"
    if flags & 0x0001:
        out += ' date1904="1"'
    shown = flags >> 13 & 3
    if shown:
        out += f' showObjects="{"placeholders" if shown == 1 else "none"}"'
    for bit, name in ((0x0008, "filterPrivacy"), (0x0040, "backupFile")):
        if flags & bit:
            out += f' {name}="1"'
    links = flags >> 8 & 3
    if links:
        out += f' updateLinks="{"never" if links == 1 else "always"}"'
    if code_name:
        out += f' codeName="{attribute(code_name)}"'
    if theme:
        out += f' defaultThemeVersion="{theme}"'
    return out + "/>"


def _calculation(data: bytes, part: str) -> str:
    f = Fields(data, part)
    engine, mode, count = f.u32(), f.u32(), f.u32()
    delta = f.f64()
    f.skip(4)
    flags = f.u16()
    out = f'<calcPr calcId="{engine}"'
    if mode != 1:
        out += f' calcMode="{"manual" if mode == 0 else "autoNoTable"}"'
    # by the specification, not captured: every formula calculated on opening
    if flags & 0x01:
        out += ' fullCalcOnLoad="1"'
    if not flags & 0x02:
        out += ' refMode="R1C1"'
    if flags & 0x04:
        out += ' iterate="1"'
    if count != 100:
        out += f' iterateCount="{count}"'
    if delta != 0.001:
        out += f' iterateDelta="{double(delta, part)}"'
    for bit, name, on in (
        (0x08, "fullPrecision", False), (0x10, "calcCompleted", True),
        (0x20, "calcOnSave", False), (0x100, "forceFullCalc", True),
    ):  # fmt: skip
        if bool(flags & bit) == on:
            out += f' {name}="{0 if name != "forceFullCalc" else 1}"'
    return out + "/>"


def _data_table(data: bytes, part: str) -> str:
    where = _box(data, part)
    f = Fields(data, part, 16)
    first_row, first_column, second_row, second_column = f.u32(), f.u32(), f.u32(), f.u32()
    flags = f.u8()
    both = flags & 0x02
    out = f'<f t="dataTable" ref="{where}" dt2D="{int(bool(both))}" dtr="{flags & 1}"'
    inputs = [(1, first_row, first_column, 0x04)]
    if both:
        inputs.append((2, second_row, second_column, 0x08))
    for number, row, column, deleted in inputs:
        if flags & deleted:
            out += f' del{number}="1"'
        elif row > _LAST_ROW or column > _LAST_COLUMN:
            raise PackageError(f"{part}: a data table's input off the sheet")
        if row <= _LAST_ROW and column <= _LAST_COLUMN:
            out += f' r{number}="{letters(column)}{row + 1}"'
    if flags & 0x10:
        out += ' ca="1"'
    return out + "/>"


@dataclass(frozen=True, slots=True)
class _External:
    """What formulas name of another workbook: its sheets and its defined names."""

    sheets: list[str]
    names: list[str]


class _Names:
    """What the workbook's formulas refer to by number (:class:`~xlio._binary._tokens.Names`)."""

    def __init__(self, package: BinaryPackage) -> None:
        self._package = package
        self._book = package._book
        self._shown: dict[int, str] = {}
        self._books: dict[int, _External] = {}
        self._local = {
            (n.scope, n.name.casefold()) for n in self._book.names if n.scope is not None
        }

    def _place(self, link: int) -> tuple[_Link, int, int]:
        if _LINK.size * link >= len(self._book.places):
            raise PackageError(f"a formula refers through link {link}, which there is not")
        number, first, last = _LINK.unpack_from(self._book.places, _LINK.size * link)
        if number >= len(self._book.links):
            raise PackageError(f"a link to workbook {number}, which there is not")
        return self._book.links[number], first, last

    def sheets(self, link: int) -> str:
        """The sheets a reference is to, with its ``!``."""
        found = self._shown.get(link)
        if found is None:
            found = self._shown[link] = self._sheets(link)
        return found

    def _sheets(self, link: int) -> str:
        to, first, last = self._place(link)
        if to.kind == "self":
            names, book = [s[0] for s in self._book.sheets], ""
        elif to.kind == "book":
            names, book = self._external(to).sheets, f"[{to.number}]"
        else:
            raise UnreadError(f"a reference through a link of kind {to.kind!r}")
        # by the specification, not captured: a reference to a sheet deleted since
        if first == -1 or last == -1:
            return f"{book}#REF!"  # a sheet deleted since
        if not 0 <= first <= last < len(names):
            raise PackageError(f"a reference to sheets {first} to {last}, which there are not")
        shown = [names[first]] if first == last else [names[first], names[last]]
        text = book + ":".join(shown)
        if all(stands_plain(name) for name in shown):
            return text + "!"
        return "'" + text.replace("'", "''") + "'!"

    def name(self, index: int, sheet: int | None) -> str:
        """A defined name, with its sheet or workbook where the formula's sheet has another."""
        if not 0 < index <= len(self._book.names):
            raise PackageError(f"a formula refers to name {index}, which there is not")
        found = self._book.names[index - 1]
        if found.scope is None:
            if sheet is not None and (sheet, found.name.casefold()) in self._local:
                return f"[0]!{found.name}"
            return found.name
        if found.scope == sheet:
            return found.name
        if found.scope >= len(self._book.sheets):
            raise PackageError(f"a name of sheet {found.scope}, which there is not")
        return f"{quoted(self._book.sheets[found.scope][0])}!{found.name}"

    def name_elsewhere(self, link: int, index: int, sheet: int | None) -> str:
        """A name behind a link: an add-in's function, another workbook's name."""
        to, first, _ = self._place(link)
        if to.kind == "self":  # one written with its sheet, its own sheet's too
            shown = self.name(index, None)
            return shown if "!" in shown else f"[0]!{shown}"
        names = to.names if to.kind == "add-in" else None
        if to.kind == "book":
            names = self._external(to).names
        if names is None:
            raise UnreadError(f"a name behind a link of kind {to.kind!r}")
        if not 0 < index <= len(names):
            raise PackageError(f"a formula refers to name {index} of a link, which there is not")
        if to.kind == "add-in":
            return names[index - 1]
        return f"{self._sheets(link) if first >= 0 else f'[{to.number}]!'}{names[index - 1]}"

    def pivot_name(self, index: int) -> str:
        """A field or an item: in a pivot table's formula only."""
        raise PackageError("a formula of a cell or a name with a pivot table's field")

    def _external(self, link: _Link) -> _External:
        found = self._books.get(link.number)
        if found is None:
            package, part = self._package, link.part
            if part is None or not package._zip_has(part):
                raise PackageError(f"external reference {link.number} leads to no part")
            sheets: list[str] = []
            names: list[str] = []
            for kind, data in package._records(part):
                if kind == 360:
                    if Fields(data, part).u16():
                        raise UnreadError("a link to another program (DDE or OLE)")
                elif kind == 359:
                    f = Fields(data, part)
                    sheets.extend(limited(f.text(), part, "a sheet's name") for _ in range(f.u32()))
                elif kind == 577:
                    names.append(limited(Fields(data, part).text(), part, "a name"))
            found = self._books[link.number] = _External(sheets, names)
        return found

    def table(self, number: int) -> tuple[str, tuple[str, ...]]:
        """A table's name and its columns'."""
        found = self._tables.get(number)
        if found is None:
            raise PackageError(f"a formula refers to table {number}, which there is not")
        return found

    @functools.cached_property
    def _tables(self) -> dict[int, tuple[str, tuple[str, ...]]]:
        package = self._package
        out: dict[int, tuple[str, tuple[str, ...]]] = {}
        parts = dict.fromkeys(
            target
            for sheet in package._positions
            for kind, target, external in package._stored_related(sheet).values()
            if kind.endswith("/table") and not external and package._zip_has(target)
        )
        for part in parts:
            number, name = 0, ""
            columns: list[str] = []
            for kind, data in package._records(part):
                if kind == 343:
                    f = Fields(data, part, 20)
                    number = f.u32()
                    f.skip(40)
                    f.wide()
                    name = limited(f.text(), part, "a table's name")
                elif kind == 347:
                    f = Fields(data, part, 24)
                    f.wide()
                    columns.append(limited(f.text(), part, "a table column's name"))
            out[number] = name, tuple(columns)
        return out


class _PivotNames(_Names):
    """What a calculated field's or item's formula refers to: fields and items as well."""

    def __init__(self, package: BinaryPackage, names: Sequence[Name]) -> None:
        super().__init__(package)
        self._pivot = names

    def pivot_name(self, index: int) -> str:
        if index >= len(self._pivot):
            raise PackageError(f"a formula refers to pivot name {index}, which there is not")
        return self._pivot[index]()
