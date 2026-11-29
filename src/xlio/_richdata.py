"""Error values written as Excel writes them: ``#VALUE!`` with a rich value behind ``vm``.

Excel caches the newer errors as ``#VALUE!`` and keeps the error in a rich value of structure
``_error`` (``errorType``, ``subType``), reached through the cell's ``vm`` (value metadata) and
``xl/metadata.xml``; capture ``error_kinds`` gives the error each ``errorType`` reads as, on both
platforms. :class:`RichErrors` hands out a ``vm`` for each such pair a cell is given, one record
per pair, numbered after the records the file holds, and then edits or adds the parts: a part
that exists keeps every byte it has but the counts it updates and the elements appended at the
end of its lists, so untouched cells' ``vm`` and ``cm`` indexes still mean what they meant.
"""

from __future__ import annotations

import posixpath
import re
import xml.etree.ElementTree as ET

from xlio._errors import ErrorCode
from xlio._package import Package, PackageError

# The record each pair is written as: (errorType, subType), the inverse of the reading
# (capture error_kinds): errorType 0 to 25 read as these pairs, subType 1 only matters for 18.
RICH: dict[ErrorCode, tuple[int, int]] = {
    ErrorCode("#VALUE!", 1): (0, 0),
    ErrorCode.SPILL: (8, 0),
    ErrorCode.CONNECT: (9, 0),
    ErrorCode.BLOCKED: (10, 0),
    ErrorCode.UNKNOWN: (11, 0),
    ErrorCode.FIELD: (12, 0),
    ErrorCode.CALC: (13, 0),
    ErrorCode("#CALC!", 15): (14, 0),
    ErrorCode.BUSY: (15, 0),
    ErrorCode("#VALUE!", 17): (16, 0),
    ErrorCode("#UNKNOWN!", 19): (18, 0),
    ErrorCode.PYTHON: (18, 1),
    ErrorCode.TIMEOUT: (19, 0),
}

_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_RD = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata"
_RD2 = "http://schemas.microsoft.com/office/spreadsheetml/2017/richdata2"
_RELS = "http://schemas.microsoft.com/office/2017/06/relationships/"
_SHEET_METADATA = (
    "http://schemas.openxmlformats.org/officeDocument/2006/relationships/sheetMetadata"
)
_HEAD = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
_RICH_TYPE = (
    b'<metadataType name="XLRICHVALUE" minSupportedVersion="120000" copy="1" pasteAll="1" '
    b'pasteValues="1" merge="1" splitFirst="1" rowColShift="1" clearFormats="1" '
    b'clearComments="1" assign="1" coerce="1"/>'
)
_RVB_URI = b"{3e2802c4-a4d2-4d8b-9148-e3be6c30e623}"
# rdRichValueTypes.xml as Excel writes it beside an error record (captured by xlrecalc:
# https://github.com/sheetmill/xlrecalc/blob/main/tests/captures/arrays_rdRichValueTypes.xml).
_FLAGS = b"".join(
    b'<key name="' + k + b'">'
    + (b'<flag name="ExcludeFromFile" value="1"/>' if k == b"_Self" else b"")
    + b'<flag name="ExcludeFromCalcComparison" value="1"/></key>'
    for k in (b"_Self", b"_DisplayString", b"_Flags", b"_Format", b"_SubLabel",
              b"_Attribution", b"_Icon", b"_Display", b"_CanonicalPropertyNames",
              b"_ClassificationId")
)  # fmt: skip
_TYPES_PART = (
    _HEAD + b'<rvTypesInfo xmlns="' + _RD2.encode() + b'" '
    b'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" mc:Ignorable="x" '
    b'xmlns:x="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><global><keyFlags>'
    + _FLAGS
    + b"</keyFlags></global></rvTypesInfo>"
)
# Each part: (relationship type, the name it is given when added, content type).
_PARTS = {
    "metadata": (_SHEET_METADATA, "metadata.xml",
                 "application/vnd.openxmlformats-officedocument.spreadsheetml.sheetMetadata+xml"),
    "values": (_RELS + "rdRichValue", "richData/rdrichvalue.xml",
               "application/vnd.ms-excel.rdrichvalue+xml"),
    "structures": (_RELS + "rdRichValueStructure", "richData/rdrichvaluestructure.xml",
                   "application/vnd.ms-excel.rdrichvaluestructure+xml"),
    "types": (_RELS + "rdRichValueTypes", "richData/rdRichValueTypes.xml",
              "application/vnd.ms-excel.rdrichvaluetypes+xml"),
}  # fmt: skip


def _local(tag: str) -> str:
    return tag.rpartition("}")[2]


def _children(data: bytes | None, name: str) -> list[ET.Element]:
    """The elements named ``name`` (any namespace) anywhere in a part, in document order."""
    if not data:
        return []
    try:
        root = ET.fromstring(data)
    except ET.ParseError as exc:
        raise PackageError(f"a part to extend is not well formed: {exc}") from exc
    return [e for e in root.iter() if _local(e.tag) == name]


def _append(
    data: bytes, element: bytes, children: bytes, n: int, before: tuple[bytes, ...] = ()
) -> bytes:
    """``data`` with ``n`` elements, ``children``, appended inside its first ``element``.

    The element's ``count``, if it has one, is raised by ``n``. A part without the element gets
    one, put before the first of ``before`` that it holds, else before its root's end tag.
    """
    m = re.search(rb"<(?P<p>[\w.-]+:)?" + element + rb"\b(?P<a>[^>]*?)(?P<e>/?)>", data)
    if m is None:
        root = re.search(rb"<(?P<p>[\w.-]+:)?[\w.-]+[\s>]", data[data.index(b"?>") + 2 :]
                         if data.startswith(b"<?") else data)  # fmt: skip
        p = (root["p"] if root else None) or b""
        made = b"<" + p + element + b' count="%d">' % n + children + b"</" + p + element + b">"
        return _insert_before(data, made, before)
    attrs = m["a"]
    counted = re.search(rb'\bcount="(\d+)"', attrs)
    if counted is not None:
        attrs = attrs.replace(counted[0], b'count="%d"' % (int(counted[1]) + n), 1)
    p = m["p"] or b""
    start = b"<" + p + element + attrs + b">"
    end = b"</" + p + element + b">"
    if m["e"]:  # <element .../>: opened to hold the children
        return data[: m.start()] + start + children + end + data[m.end() :]
    close = data.index(end, m.end())
    return data[: m.start()] + start + data[m.end() : close] + children + data[close:]


class RichErrors:
    """The ``vm`` of each rich error a written cell is given, and the parts that hold them.

    Args:
        package: The workbook's package.
        workbook_part: The workbook part's name.
        metadata: The metadata part's bytes when the writer adds one of its own (for dynamic
            arrays), else ``None``.
    """

    def __init__(self, package: Package, workbook_part: str, metadata: bytes | None) -> None:
        self._package = package
        self._workbook = workbook_part
        self._folder = posixpath.dirname(workbook_part)
        rels = package.relationships(workbook_part)
        self._existing: dict[str, str] = {}
        for typ, target, external in rels.values():
            for kind, (rel_type, _, _) in _PARTS.items():
                if typ == rel_type and not external and target in package.names:
                    self._existing.setdefault(kind, target)
        meta = metadata if metadata is not None else self._read("metadata")
        value_metadata = _children(meta, "valueMetadata")
        self._vm_base = len(value_metadata[0]) if value_metadata else 0
        values = self._read("values")
        self._rv_base = len(_children(values, "rv"))
        self._pairs: list[ErrorCode] = []

    def _read(self, kind: str) -> bytes | None:
        part = self._existing.get(kind)
        return self._package.read(part) if part is not None else None

    def vm(self, error: ErrorCode) -> int | None:
        """The ``vm`` a cell holding ``error`` is written with; ``None`` for one written as text."""
        if error not in RICH:
            return None
        if error not in self._pairs:
            self._pairs.append(error)
        return self._vm_base + self._pairs.index(error) + 1

    def finish(
        self, replaced: dict[str, bytes], added: dict[str, bytes], metadata: str | None
    ) -> None:
        """Write the records handed out into the parts.

        ``replaced`` takes the parts the package holds, ``added`` the new ones; ``metadata``
        names a metadata part the writer already added.
        """
        if not self._pairs:
            return
        rels_part = posixpath.join(
            self._folder, "_rels", posixpath.basename(self._workbook) + ".rels"
        )
        new_parts: dict[str, str] = {}

        def current(kind: str) -> tuple[str, bytes | None]:
            if kind == "metadata" and metadata is not None:
                return metadata, added[metadata]
            part = self._existing.get(kind)
            if part is None:
                return posixpath.join(self._folder, _PARTS[kind][1]), None
            return part, replaced.get(part, self._package.read(part))

        def put(kind: str, part: str, data: bytes, was: bytes | None) -> None:
            if was is not None and (part in self._package.names):
                replaced[part] = data
            else:
                added[part] = data
                if not (kind == "metadata" and metadata is not None):
                    new_parts[kind] = part

        # the structure: an _error one of exactly errorType and subType, or a new one
        part, data = current("structures")
        structures = _children(data, "s")
        index = next((k for k, s in enumerate(structures) if s.get("t") == "_error" and
                      [x.get("n") for x in s if _local(x.tag) == "k"] == ["errorType", "subType"]),
                     None)  # fmt: skip
        if index is None:
            index = len(structures)
            s = b'<s t="_error"><k n="errorType" t="i"/><k n="subType" t="i"/></s>'
            body = (
                data
                or _HEAD + b'<rvStructures xmlns="' + _RD.encode() + b'" count="0"></rvStructures>'
            )
            put("structures", part, _append(body, b"rvStructures", s, 1), data)

        part, data = current("values")
        records = b"".join(
            b'<rv s="%d"><v>%d</v><v>%d</v></rv>' % (index, *RICH[e]) for e in self._pairs
        )
        body = data or _HEAD + b'<rvData xmlns="' + _RD.encode() + b'" count="0"></rvData>'
        put("values", part, _append(body, b"rvData", records, len(self._pairs)), data)

        if "types" not in self._existing and data is None:
            put("types", posixpath.join(self._folder, _PARTS["types"][1]), _TYPES_PART, None)

        part, data = current("metadata")
        body = data or _HEAD + (
            b'<metadata xmlns="' + _MAIN.encode() + b'"><metadataTypes count="0"></metadataTypes>'
            b"</metadata>"
        )
        types = [e.get("name") for e in _children(body, "metadataType")]
        if "XLRICHVALUE" not in types:
            body = _append(body, b"metadataTypes", _RICH_TYPE, 1)
            types.append("XLRICHVALUE")
        t = types.index("XLRICHVALUE") + 1
        future = next((f for f in _children(body, "futureMetadata") if f.get("name") ==
                       "XLRICHVALUE"), None)  # fmt: skip
        first = len([b for b in future if _local(b.tag) == "bk"]) if future is not None else 0
        prefix = self._rd_prefix(body)
        if prefix is None:
            declared = rb'<\1 xmlns:xlrd="' + _RD.encode() + b'"'
            body = re.sub(rb"<((?:[\w.-]+:)?metadata\b)", declared,
                          body, count=1)  # fmt: skip
            prefix = b"xlrd"
        rvbs = b"".join(
            b'<bk><extLst><ext uri="'
            + _RVB_URI
            + b'"><'
            + prefix
            + b':rvb i="%d"/></ext></extLst></bk>' % (self._rv_base + k)
            for k in range(len(self._pairs))
        )
        if future is not None:
            body = _append_future(body, rvbs, len(self._pairs))
        else:
            made = b'<futureMetadata name="XLRICHVALUE" count="%d">' % len(self._pairs) + rvbs
            made += b"</futureMetadata>"
            body = _insert_before(body, made, (b"cellMetadata", b"valueMetadata", b"extLst"))
        bks = b"".join(b'<bk><rc t="%d" v="%d"/></bk>' % (t, first + k)
                       for k in range(len(self._pairs)))  # fmt: skip
        body = _append(body, b"valueMetadata", bks, len(self._pairs), before=(b"extLst",))
        put("metadata", part, body, data)

        if new_parts:
            rels = replaced.get(rels_part, self._package.read(rels_part))
            ids = set(re.findall(rb'\bId="([^"]*)"', rels))
            more = b""
            n = 1
            for kind, name in new_parts.items():
                while f"rId{n}".encode() in ids:
                    n += 1
                ids.add(f"rId{n}".encode())
                target = posixpath.relpath(name, self._folder or ".")
                more += (f'<Relationship Id="rId{n}" Type="{_PARTS[kind][0]}" '
                         f'Target="{target}"/>').encode()  # fmt: skip
            replaced[rels_part] = at_root_end(rels, b"Relationships", more)
            types_part = replaced.get(
                "[Content_Types].xml", self._package.read("[Content_Types].xml")
            )
            overrides = b"".join(
                f'<Override PartName="/{name}" ContentType="{_PARTS[kind][2]}"/>'.encode()
                for kind, name in new_parts.items()
            )
            replaced["[Content_Types].xml"] = at_root_end(types_part, b"Types", overrides)

    @staticmethod
    def _rd_prefix(metadata: bytes) -> bytes | None:
        """The prefix the metadata part's root binds to the rich-data namespace, if any."""
        root = re.search(rb"<(?:[\w.-]+:)?metadata\b[^>]*>", metadata)
        if root is None:
            return None
        m = re.search(rb'xmlns:([\w.-]+)="' + re.escape(_RD.encode()) + rb'"', root[0])
        if m is not None:
            return m[1]
        if re.search(rb"xmlns:xlrd=", root[0]):  # bound to another namespace: not ours to reuse
            raise PackageError("metadata.xml binds the prefix xlrd to another namespace")
        return None


_LISTS = (b"metadataTypes", b"metadataStrings", b"mdxMetadata", b"futureMetadata",
          b"cellMetadata", b"valueMetadata")  # fmt: skip


def _insert_before(data: bytes, made: bytes, before: tuple[bytes, ...]) -> bytes:
    """``data`` with ``made`` put before the first of ``before`` among the root's children.

    An ``extLst`` counts only after the root's lists (a record's own ``extLst`` is inside
    them); with none of ``before``, ``made`` goes before the root's end tag.
    """
    ends = [m.end() for tag in _LISTS
            for m in re.finditer(rb"</(?:[\w.-]+:)?" + tag + rb">|<(?:[\w.-]+:)?" + tag +
                                 rb"\b[^>]*/>", data)]  # fmt: skip
    after = max(ends, default=0)
    for tag in before:
        at = re.compile(rb"<(?:[\w.-]+:)?" + tag + rb"\b").search(
            data, after if tag == b"extLst" else 0
        )
        if at is not None:
            return data[: at.start()] + made + data[at.start() :]
    end = data.rindex(b"</")
    return data[:end] + made + data[end:]


def _append_future(data: bytes, rvbs: bytes, n: int) -> bytes:
    """``data`` with ``rvbs`` appended to its XLRICHVALUE ``futureMetadata``."""
    m = re.search(
        rb'<(?P<p>[\w.-]+:)?futureMetadata\b(?P<a>[^>]*\bname="XLRICHVALUE"[^>]*?)>', data
    )
    if m is None:
        raise PackageError("metadata.xml: an XLRICHVALUE futureMetadata that cannot be extended")
    attrs = m["a"]
    counted = re.search(rb'\bcount="(\d+)"', attrs)
    if counted is not None:
        attrs = attrs.replace(counted[0], b'count="%d"' % (int(counted[1]) + n), 1)
    p = m["p"] or b""
    close = data.index(b"</" + p + b"futureMetadata>", m.end())
    head = data[: m.start()] + b"<" + p + b"futureMetadata" + attrs + b">"
    return head + data[m.end() : close] + rvbs + data[close:]


def at_root_end(data: bytes, root: bytes, children: bytes) -> bytes:
    """``data`` with ``children`` at the end of its root ``root`` (``<root/>`` or not)."""
    closed = re.search(rb"<(?P<p>[\w.-]+:)?" + root + rb"\b(?P<a>[^>]*?)/>", data)
    if closed is not None:
        p = closed["p"] or b""
        whole = b"<" + p + root + closed["a"] + b">" + children + b"</" + p + root + b">"
        return data[: closed.start()] + whole + data[closed.end() :]
    return re.sub(rb"</([\w.-]+:)?" + root + rb">", lambda m: children + m[0], data, count=1)
