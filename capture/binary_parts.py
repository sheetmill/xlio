"""The accounts and paths a binary workbook (``.xlsb``) holds in its records, found and taken out.

Excel writes into an ``.xlsb`` what it writes into an ``.xlsx``: the folder the workbook was saved
in (``BrtAbsPath15``), the author of each note (``BrtCommentAuthor``), who has the file open for
writing (``BrtFileSharing``), who refreshed a pivot cache (``BrtBeginPivotCacheDef``), whose view of
a shared workbook it keeps (``BrtUserBookView``), how a connection signs in
(``BrtBeginExtConnection``). There they
are UTF-16 text inside records, which a search for the text itself passes over.
:func:`narrowed` gives such text to a search, :func:`people` names the accounts, and
:func:`cleaned` gives a part without them.
"""

from __future__ import annotations

import io
import re
import struct
import zipfile
from collections.abc import Collection, Iterator

from capture.identity import ANONYMOUS, SCRIPT_AUTHORS, author_kept
from xlio._binary._records import records

_CONTENT, _CONTENT_END = 37, 38  # BrtACBegin, BrtACEnd
_FOLDER = 2071
_AUTHOR = 632
_SHARING = (548, 676)
_PIVOT_CACHE = 179
_NAMING = {397: "a person's view", 201: "a connection"}
"""Records that may name an account or a machine, which no capture has a use for."""
_NAMED = 16  # where a pivot cache's record says whether it names who refreshed it, by its first bit
_NAME = 21  # and where the name stands
REFRESHED = "user"
"""The name the pivot captures give whoever refreshed a cache."""


def narrowed(data: bytes) -> list[bytes]:
    """``data`` with every other byte left out, from either start: its UTF-16 text as ASCII."""
    return [data[0::2], data[1::2]]


_DEVICE = 64
"""The bytes of the device name that begins Windows's printer settings (``DEVMODEW``)."""


def printer_settings(name: str) -> bool:
    """Whether a part holds a printer's settings."""
    return re.search(r"(?:^|/)printerSettings[^/]*\.bin$", name) is not None


def device(settings: bytes) -> str:
    """The name of the printer that Windows's settings of one begin with, ``""`` for none."""
    return settings[:_DEVICE].decode("utf-16-le", "replace").partition("\0")[0]


def without_device(settings: bytes) -> bytes:
    """A printer's settings with its name blank: a network printer's says whose it is."""
    if settings.lstrip()[:1] == b"<":
        raise SystemExit("a printer's settings in XML (a Mac's), whose names are not blanked")
    return bytes(min(_DEVICE, len(settings))) + settings[_DEVICE:]


def _wide(data: bytes, at: int = 0) -> str:
    count = struct.unpack_from("<I", data, at)[0]
    if count == 0xFFFFFFFF:
        return ""
    return data[at + 4 : at + 4 + 2 * count].decode("utf-16-le", "replace")


def _text(value: str) -> bytes:
    data = value.encode("utf-16-le")
    return struct.pack("<I", len(data) // 2) + data


def _refreshed(body: bytes) -> str:
    """Who refreshed a pivot cache, ``""`` where its record names nobody."""
    return _wide(body, _NAME) if body[_NAMED] & 1 else ""


def _record(kind: int, data: bytes) -> bytes:
    head = bytes([kind]) if kind < 0x80 else bytes([kind & 0x7F | 0x80, kind >> 7])
    left = len(data)
    size = b""
    while True:
        size += bytes([left & 0x7F | (0x80 if left > 0x7F else 0)])
        left >>= 7
        if not left:
            return head + size + data


def holds_records(name: str) -> bool:
    """Whether a part of an ``.xlsb`` holds records."""
    return name.endswith(".bin") and "printerSettings" not in name and "vba" not in name


def _parts(workbook: bytes) -> Iterator[tuple[str, bytes]]:
    """The parts of a binary workbook that hold records."""
    with zipfile.ZipFile(io.BytesIO(workbook)) as z:
        if "xl/workbook.bin" in z.namelist():
            for name in z.namelist():
                if holds_records(name):
                    yield name, z.read(name)


def people(workbook: bytes, authors: Collection[str] = SCRIPT_AUTHORS) -> list[str]:
    """What in a workbook's records names an account or the folder it was saved in."""
    found = []
    for name, data in _parts(workbook):
        for kind, body in records(io.BytesIO(data), name):
            if kind == _FOLDER:
                found.append(f"{name}: absPath")
            elif kind == _AUTHOR and not author_kept(_wide(body), (*authors, "", ANONYMOUS)):
                found.append(f"{name}: author {_wide(body)!r}")
            elif kind in _NAMING:
                found.append(f"{name}: {_NAMING[kind]}")
            elif kind in _SHARING:
                found.append(f"{name}: fileSharing")
            elif kind == _PIVOT_CACHE and _refreshed(body) not in ("", REFRESHED, ANONYMOUS):
                found.append(f"{name}: refreshedBy {_refreshed(body)!r}")
    return found


def cleaned(name: str, data: bytes, authors: Collection[str] = SCRIPT_AUTHORS) -> bytes:
    """A part's records without the folder the workbook was saved in, its authors anonymous."""
    held = list(records(io.BytesIO(data), name))
    folders = {k for k, (kind, _) in enumerate(held) if kind == _FOLDER}
    out = []
    for k, (kind, body) in enumerate(held):
        if (
            k in folders
            or (kind == _CONTENT and k + 1 in folders)
            or (kind == _CONTENT_END and k - 1 in folders)
        ):
            continue
        if kind == _AUTHOR and _wide(body) and not author_kept(_wide(body), authors):
            body = _text(ANONYMOUS)
        if kind == _PIVOT_CACHE and _refreshed(body) not in ("", REFRESHED):
            end = _NAME + 4 + len(_refreshed(body).encode("utf-16-le"))
            body = body[:_NAME] + _text(REFRESHED) + body[end:]
        out.append(_record(kind, body))
    return b"".join(out)
