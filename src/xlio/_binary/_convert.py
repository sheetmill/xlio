"""What the converters of a binary part's records share: which list is open, and where."""

from __future__ import annotations

import uuid
from collections.abc import Callable
from typing import ClassVar

from xlio._binary._markup import NotRead, escaped, preserved
from xlio._binary._records import Fields
from xlio._binary._tokens import UnreadError
from xlio._package import PackageError

__all__ = ["Converter", "Read", "guid"]

Read = Callable[[Fields], tuple[str, str]]
"""Reads a record: the XML it opens with, and what closes it."""


def guid(data: bytes) -> str:
    """A GUID's 16 bytes as text."""
    return "{" + str(uuid.UUID(bytes_le=data)).upper() + "}"


class Converter:
    """Converts the records of one group, one at a time (:meth:`take`).

    A list's records are taken between the one that opens it and the one that closes it; a record
    anywhere else is damage.
    """

    LISTS: ClassVar[dict[int, tuple[int, str, tuple[str, ...]]]] = {}
    """The records that open a list: the record that closes it, its name, where it may stand."""
    ITEMS: ClassVar[dict[int, tuple[str, ...]]] = {}
    """The other records, and the lists they may stand in, ``""`` for none."""
    KINDS: ClassVar[frozenset[int]] = frozenset()
    """Every record the converter takes."""

    def __init_subclass__(cls) -> None:
        cls.KINDS = frozenset(cls.LISTS) | {e for e, _, _ in cls.LISTS.values()} | set(cls.ITEMS)

    def __init__(self, part: str, out: NotRead) -> None:
        self._part = part
        self._out = out
        self._open: list[tuple[str, int, str]] = []  # each list open: name, last record, its end
        self._records: dict[int, Read] = {}

    @property
    def open(self) -> str:
        """The list that is open, ``""`` for none."""
        return self._open[-1][0] if self._open else ""

    def take(self, kind: int, data: bytes) -> str:
        """The XML of a record of :attr:`KINDS`."""
        read = self._records.get(kind)
        if read is None:
            if not self._open or self._open[-1][1] != kind:
                raise PackageError(f"{self._part}: a list ends that is not open (type {kind})")
            return self._open.pop()[2]
        last, name, places = self.LISTS.get(kind) or (0, "", self.ITEMS[kind])
        if self.open not in places:
            raise PackageError(f"{self._part}: a record of type {kind} out of its place")
        text, end = read(Fields(data, self._part))
        if last:
            self._open.append((name, last, end))
            return text
        return text + end

    def _one(self, names: tuple[str, ...], code: int, what: str) -> str:
        if not 0 <= code < len(names):
            raise PackageError(f"{self._part}: {what} {code}, which there is not")
        return names[code]

    def _element(self, name: str, read: Callable[[], str], path: str) -> str:
        """A formula's element; nothing for one that is not read, which is said at ``path``."""
        try:
            text = read()
        except UnreadError:
            self._out.add(path)
            return ""
        return f"<{name}{preserved(text)}>{escaped(text)}</{name}>"
