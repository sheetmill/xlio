"""Edits to a package's parts, saved in one atomic write (private: the writer's foundation).

A :class:`PackageEdit` collects what changes in a package: parts replaced (whole, or streamed
from a spooled file), added with their content types, or removed with their relationships and
content types; relationships added between parts. :meth:`PackageEdit.save` writes the result
to a temporary file beside the target and moves it into place: every part not changed is copied
as stored (its compressed bytes, method and checksum), in the package's own order, the added
parts after them.

XML is never parsed and written back here. A change to a part is a byte-level insertion or
removal (:func:`at_root_end`, :func:`without_empty`), so everything the edit does not touch,
unknown elements and attributes, namespace prefixes and declarations, ``mc:Ignorable``, comments
and whitespace, stays as written.
"""

from __future__ import annotations

import io
import os
import posixpath
import re
import shutil
import tempfile
import zipfile
from contextlib import AbstractContextManager, ExitStack, nullcontext
from pathlib import Path
from typing import BinaryIO

from xlio import _fresh
from xlio._package import Package
from xlio._zip import ZipWriter

__all__ = ["CONTENT_TYPES", "PackageEdit", "at_root_end", "rels_part", "unprefixed",
           "without_empty"]  # fmt: skip

CONTENT_TYPES = "[Content_Types].xml"
_MAIN_NS = b"http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_CHUNK = 1 << 16
_ZIP64_ABOVE = 2 << 30  # a rewritten part larger than this in the source reserves Zip64 room
_RELATIONSHIP = re.compile(rb"<(?:[\w.-]+:)?Relationship\b[^>]*?/>")


def at_root_end(data: bytes, root: bytes, children: bytes) -> bytes:
    """``data`` with ``children`` at the end of its root ``root`` (``<root/>`` or not)."""
    closed = re.search(rb"<(?P<p>[\w.-]+:)?" + root + rb"\b(?P<a>[^>]*?)/>", data)
    if closed is not None:
        p = closed["p"] or b""
        whole = b"<" + p + root + closed["a"] + b">" + children + b"</" + p + root + b">"
        return data[: closed.start()] + whole + data[closed.end() :]
    return re.sub(rb"</([\w.-]+:)?" + root + rb">", lambda m: children + m[0], data, count=1)


def unprefixed(data: bytes) -> bytes:
    """A part written with a prefix on the main namespace's elements, as Excel writes it.

    Other programs write ``<x:styleSheet xmlns:x="...">``; Excel writes the parts it
    saves without one, the namespace the default. Unchanged when the root has no prefix, its
    prefix is not the main namespace's, or the root declares another default namespace.
    """
    root = re.match(rb"\s*(?:<\?xml\b[^>]*\?>)?\s*<([\w.-]+):[\w.-]+\b[^>]*>", data)
    if root is None:
        return data
    prefix = re.escape(root[1])
    declared = re.compile(rb"\sxmlns:" + prefix + b'="' + re.escape(_MAIN_NS) + b'"')
    default = re.search(rb'\sxmlns="([^"]*)"', root[0])
    if not declared.search(root[0]) or (default is not None and default[1] != _MAIN_NS):
        return data
    named = b"" if default is not None else b' xmlns="' + _MAIN_NS + b'"'
    head = declared.sub(lambda _: named, root[0], count=1)
    data = head + data[root.end() :]
    return re.sub(rb"<(/?)" + prefix + rb":", rb"<\1", data)


def without_empty(data: bytes, element: bytes, attribute: bytes, value: str) -> bytes:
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


def rels_part(part: str) -> str:
    """The relationships part of ``part`` (``""`` is the package itself)."""
    return posixpath.join(posixpath.dirname(part), "_rels", posixpath.basename(part) + ".rels")


def _source_of(rels: str) -> str:
    folder, name = posixpath.split(rels)
    return posixpath.join(posixpath.dirname(folder), name.removesuffix(".rels"))


def _attr(element: bytes, name: bytes) -> str | None:
    m = re.search(rb"\b" + name + rb"""\s*=\s*(?:"([^"]*)"|'([^']*)')""", element)
    if m is None:
        return None
    return (m[1] if m[1] is not None else m[2]).decode("utf-8", "replace")


class PackageEdit:
    """What changes in ``package``; nothing is written until :meth:`save`.

    Part names are as the package stores them (``xl/worksheets/sheet1.xml``, no leading ``/``).
    """

    def __init__(self, package: Package) -> None:
        self._package = package
        self._replaced: dict[str, bytes] = {}
        self._spooled: dict[str, BinaryIO] = {}
        self._added: dict[str, bytes] = {}
        self._removed: set[str] = set()

    # Reading the edited package --------------------------------------------------------------

    def exists(self, name: str) -> bool:
        """Whether the edited package holds ``name``."""
        if name in self._removed:
            return False
        return name in self._added or name in self._package.names

    def read(self, name: str) -> bytes:
        """A part as edited so far (not one streamed from a spool).

        Raises:
            KeyError: The edited package does not hold ``name``.
        """
        if name in self._removed:
            raise KeyError(name)
        if name in self._added:
            return self._added[name]
        if name in self._replaced:
            return self._replaced[name]
        return self._package.read(name)

    def open_part(self, name: str) -> AbstractContextManager[BinaryIO]:
        """A part as edited so far, for streaming: ``with edit.open_part(name) as stream``.

        Raises:
            KeyError: The edited package does not hold ``name``.
        """
        if name in self._removed:
            raise KeyError(name)
        if name in self._added:
            return io.BytesIO(self._added[name])
        if name in self._replaced:
            return io.BytesIO(self._replaced[name])
        if name in self._spooled:
            spool = self._spooled[name]
            spool.seek(0)
            return nullcontext(spool)  # the edit keeps it open
        return self._package.part(name)

    def set_stream(self, name: str, spool: BinaryIO) -> None:
        """Replace a part with the contents of ``spool``, kept open by the caller until saved."""
        if name in self._package.names and name not in self._removed and name not in self._added:
            self.set_spooled(name, spool)
        else:
            spool.seek(0)
            self.set(name, spool.read())

    def copy(self) -> PackageEdit:
        """Another edit holding the same changes, changed from here on without this one."""
        other = PackageEdit(self._package)
        other._replaced = dict(self._replaced)
        other._spooled = dict(self._spooled)  # read only, never written again
        other._added = dict(self._added)
        other._removed = set(self._removed)
        return other

    def is_new(self, name: str) -> bool:
        """Whether ``name`` was added by this edit."""
        return name in self._added

    def changed(self, name: str) -> bool:
        """Whether this edit replaced or added ``name``."""
        return name in self._replaced or name in self._spooled or name in self._added

    def free_name(self, pattern: str) -> str:
        """The first name ``pattern.format(n)`` for n = 1, 2, ... that no part has."""
        n = 1
        while self.exists(pattern.format(n)):
            n += 1
        return pattern.format(n)

    # Changing parts ----------------------------------------------------------------------------

    def set(self, name: str, data: bytes) -> None:
        """Replace a part the edited package holds, one the package had or one added."""
        if name in self._added:
            self._added[name] = data
        elif self.exists(name):
            self._replaced[name] = data
            self._spooled.pop(name, None)
        else:
            raise KeyError(name)

    def set_spooled(self, name: str, spool: BinaryIO) -> None:
        """Replace a part the package had with the contents of ``spool`` (kept open by caller)."""
        if name not in self._package.names or name in self._removed:
            raise KeyError(name)
        self._spooled[name] = spool
        self._replaced.pop(name, None)

    def add(self, name: str, data: bytes, content_type: str | None) -> None:
        """Add a part, with an ``Override`` for its content type.

        ``content_type`` ``None`` leaves it to a ``Default`` for its extension
        (:meth:`ensure_default`).

        Raises:
            ValueError: The edited package already holds ``name``.
        """
        if self.exists(name):
            raise ValueError(f"{name}: the package already holds it")
        if name in self._removed:  # removed earlier in this edit: the stored part replaced
            self._removed.discard(name)
            self._replaced[name] = data
        else:
            self._added[name] = data
        if content_type is not None:
            override = f'<Override PartName="/{name}" ContentType="{content_type}"/>'.encode()
            self._edit_types(lambda t: at_root_end(t, b"Types", override))

    def ensure_default(self, extension: str, content_type: str) -> None:
        """A ``Default`` content type for ``extension``, unless one is there."""
        types = self.read(CONTENT_TYPES)
        if re.search(rb"""\bExtension\s*=\s*["']""" + re.escape(extension.encode()) + rb"""["']""",
                     types, re.IGNORECASE):  # fmt: skip
            return
        default = f'<Default Extension="{extension}" ContentType="{content_type}"/>'.encode()
        self._edit_types(lambda t: at_root_end(t, b"Types", default))

    def remove(self, name: str) -> None:
        """Remove a part, with its ``Override``, the relationships to it and its own rels part."""
        if not self.exists(name):
            raise KeyError(name)
        self._added.pop(name, None)
        self._replaced.pop(name, None)
        self._spooled.pop(name, None)
        if name in self._package.names:
            self._removed.add(name)
        self._edit_types(lambda t: without_empty(t, b"Override", b"PartName", "/" + name))
        for rels in [n for n in self._names() if n.endswith(".rels")]:
            data = self.read(rels)
            ids = [
                rid
                for rid, target, external in self._relationships(rels, data)
                if target == name and not external
            ]
            for rid in ids:
                data = without_empty(data, b"Relationship", b"Id", rid)
            if ids:
                self.set(rels, data)
        own = rels_part(name)
        if self.exists(own):
            self.remove(own)

    def relate(self, source: str, target: str, kind: str, *, external: bool = False) -> str:
        """Relate ``source`` (``""``: the package) to ``target``; returns the new id.

        The relationship has type ``kind`` and the lowest free id ``rIdN``; the relationships part
        is created if ``source`` has none.
        """
        rels = rels_part(source)
        if self.exists(rels):
            data = self.read(rels)
        else:
            data = (
                b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
                b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/'
                b'relationships"/>'
            )
            self.ensure_default("rels", "application/vnd.openxmlformats-package.relationships+xml")
            self.add(rels, data, None)
        ids = set(re.findall(rb'\bId="([^"]*)"', data))
        n = 1
        while f"rId{n}".encode() in ids:
            n += 1
        rid = f"rId{n}"
        where = target if external else posixpath.relpath(target, posixpath.dirname(source) or ".")
        mode = ' TargetMode="External"' if external else ""
        made = f'<Relationship Id="{rid}" Type="{kind}" Target="{where}"{mode}/>'.encode()
        self.set(rels, at_root_end(data, b"Relationships", made))
        return rid

    def relationships(self, source: str) -> list[tuple[str, str, str, bool]]:
        """``source``'s relationships as edited: (id, type, target part or URL, external)."""
        rels = rels_part(source)
        if not self.exists(rels):
            return []
        out = []
        for m in _RELATIONSHIP.finditer(self.read(rels)):
            rid, kind = _attr(m[0], b"Id"), _attr(m[0], b"Type")
            target, mode = _attr(m[0], b"Target"), _attr(m[0], b"TargetMode")
            if rid is None or kind is None or target is None:
                continue
            external = (mode or "").lower() == "external"
            out.append((rid, kind, target if external else self._resolve(source, target), external))
        return out

    # Saving ------------------------------------------------------------------------------------

    def save(
        self, target: str | os.PathLike[str], source: str | os.PathLike[str] | BinaryIO
    ) -> None:
        """Write the edited package to ``target`` atomically; ``target`` may be ``source``.

        ``source`` is where the package's stored bytes are copied from. The target keeps its
        own mode if it exists, else takes the source file's, else the umask's.
        """
        target = Path(target)
        handle, temp = tempfile.mkstemp(prefix=f".{target.name}.", suffix=".tmp", dir=target.parent)
        try:
            with os.fdopen(handle, "w+b") as out:
                self.save_to(out, source)
                out.flush()
                os.fsync(out.fileno())
            if target.exists():
                shutil.copymode(target, temp)
            elif isinstance(source, (str, os.PathLike)):
                shutil.copymode(source, temp)
            else:
                os.chmod(temp, 0o666 & ~_umask())
            os.replace(temp, target)
        except BaseException:
            Path(temp).unlink(missing_ok=True)
            raise

    def save_to(self, out: BinaryIO, source: str | os.PathLike[str] | BinaryIO) -> None:
        """Write the edited package to the binary stream ``out``; ``source`` as for :meth:`save`."""
        with ExitStack() as stack:
            raw: BinaryIO
            if isinstance(source, (str, os.PathLike)):
                raw = stack.enter_context(open(source, "rb"))
            else:
                raw = source
            zw = ZipWriter(out, self._package.comment)
            for info in self._package.infos():
                name = info.filename
                if name in self._removed:
                    continue
                if name in self._replaced:
                    zw.start(info)
                    zw.write(self._replaced[name])
                    zw.finish()
                elif name in self._spooled:
                    spool = self._spooled[name]
                    size = spool.seek(0, os.SEEK_END)
                    spool.seek(0)
                    zw.start(info, zip64=max(size, info.file_size) > _ZIP64_ABOVE)
                    while chunk := spool.read(_CHUNK):
                        zw.write(chunk)
                    zw.finish()
                else:
                    zw.copy(raw, info)
            for name, data in self._added.items():
                zw.start(zipfile.ZipInfo(name, _fresh.local_time()[:6]))
                zw.write(data)
                zw.finish()
            zw.close()

    # Internals ---------------------------------------------------------------------------------

    def _names(self) -> list[str]:
        kept = [n for n in self._package.names if n not in self._removed]
        return kept + [n for n in self._added if n not in kept]

    def _edit_types(self, change: object) -> None:
        self.set(CONTENT_TYPES, change(self.read(CONTENT_TYPES)))  # type: ignore[operator]

    def _relationships(self, rels: str, data: bytes) -> list[tuple[str, str, bool]]:
        source = _source_of(rels)
        out = []
        for m in _RELATIONSHIP.finditer(data):
            rid, target = _attr(m[0], b"Id"), _attr(m[0], b"Target")
            if rid is None or target is None:
                continue
            external = (_attr(m[0], b"TargetMode") or "").lower() == "external"
            out.append((rid, target if external else self._resolve(source, target), external))
        return out

    @staticmethod
    def _resolve(source: str, target: str) -> str:
        if target.startswith("/"):
            return posixpath.normpath(target.lstrip("/"))
        return posixpath.normpath(posixpath.join(posixpath.dirname(source), target))


def _umask() -> int:
    mask = os.umask(0)
    os.umask(mask)
    return mask
