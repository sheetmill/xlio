"""The text of a VBA project (``xl/vbaProject.bin``), for the scan of committed workbooks.

A VBA project is a compound file ([MS-CFB]) whose ``dir`` stream and module sources are
compressed ([MS-OVBA] 2.4.1): compression splits strings, so a home-directory path in a
type-library reference or a module escapes a scan of the stored bytes. :func:`texts` gives
every stream as stored, the ``dir`` stream decompressed, and each module's source decompressed
from the offset ``dir`` gives, for the scan to read as it reads every other part.

Standard library only; a reader for workbooks this project commits, bounded so a damaged file
fails rather than loops: [MS-CFB] https://learn.microsoft.com/openspecs/windows_protocols/ms-cfb,
[MS-OVBA] https://learn.microsoft.com/openspecs/office_file_formats/ms-ovba.
"""

from __future__ import annotations

import struct
from collections.abc import Callable

SIGNATURE = b"\xd0\xcf\x11\xe0\xa1\xb1\x1a\xe1"
_SPECIAL = 0xFFFFFFFA  # this and above: no sector (end of chain, free, FAT and DIFAT marks)
_LIMIT = 64 << 20  # bytes of any one stream, decompressed or not


class CompoundFile:
    """The streams of a compound file, by path (``VBA/dir``, ``PROJECT``)."""

    def __init__(self, data: bytes) -> None:
        if data[:8] != SIGNATURE:
            raise ValueError("not a compound file")
        self.data = data
        shift, mini_shift = struct.unpack_from("<HH", data, 30)
        self.size, self.mini_size = 1 << shift, 1 << mini_shift
        (_, dir_start, _, self.cutoff, mini_fat_start, mini_fat_count, difat_start,
         difat_count) = struct.unpack_from("<IIIIIIII", data, 44)  # fmt: skip
        difat = list(struct.unpack_from("<109I", data, 76))
        sector = difat_start
        for _ in range(difat_count):
            if sector >= _SPECIAL:
                break
            block = self._sector(sector)
            entries = struct.unpack_from(f"<{self.size // 4}I", block)
            difat += entries[:-1]
            sector = entries[-1]
        self.fat: list[int] = []
        for sector in difat:
            if sector < _SPECIAL:
                self.fat += struct.unpack_from(f"<{self.size // 4}I", self._sector(sector))
        directory = self._chain(dir_start, self.fat, self._sector)
        self.entries = [directory[k : k + 128] for k in range(0, len(directory) - 127, 128)]
        mini_fat_data = (
            self._chain(mini_fat_start, self.fat, self._sector) if mini_fat_count else b""
        )
        self.mini_fat = list(struct.unpack_from(f"<{len(mini_fat_data) // 4}I", mini_fat_data))
        root = self.entries[0]
        self.mini_stream = self._chain(*struct.unpack_from("<I", root, 116), self.fat, self._sector)
        self.streams: dict[str, bytes] = {}
        self._walk(struct.unpack_from("<I", root, 76)[0], "", set())

    def _sector(self, n: int) -> bytes:
        at = (n + 1) * self.size
        if at >= len(self.data):  # the last sector may be short, not missing
            raise ValueError("a sector past the end")
        return self.data[at : at + self.size]

    def _mini(self, n: int) -> bytes:
        at = n * self.mini_size
        return self.mini_stream[at : at + self.mini_size]

    @staticmethod
    def _chain(start: int, fat: list[int], read: Callable[[int], bytes]) -> bytes:
        out = bytearray()
        seen: set[int] = set()
        n = start
        while n < _SPECIAL:
            if n in seen or n >= len(fat) or len(out) > _LIMIT:
                raise ValueError("a sector chain loops, runs on or leaves the table")
            seen.add(n)
            out += read(n)
            n = fat[n]
        return bytes(out)

    def _walk(self, n: int, prefix: str, seen: set[int]) -> None:
        if n >= len(self.entries) or n in seen:
            return
        seen.add(n)
        entry = self.entries[n]
        length = struct.unpack_from("<H", entry, 64)[0]
        name = entry[: max(length - 2, 0)].decode("utf-16-le", "replace")
        kind = entry[66]
        left, right, child = struct.unpack_from("<III", entry, 68)
        start, size = struct.unpack_from("<IQ", entry, 116)
        self._walk(left, prefix, seen)
        self._walk(right, prefix, seen)
        if kind == 2:  # a stream
            size = min(size, _LIMIT)
            if size < self.cutoff:
                data = self._chain(start, self.mini_fat, self._mini)
            else:
                data = self._chain(start, self.fat, self._sector)
            self.streams[prefix + name] = data[:size]
        elif kind == 1:  # a storage
            self._walk(child, prefix + name + "/", seen)


def decompress(data: bytes) -> bytes:
    """A compressed container ([MS-OVBA] 2.4.1) decompressed."""
    if not data or data[0] != 1:
        raise ValueError("not a compressed container")
    out = bytearray()
    at = 1
    while at + 2 <= len(data):
        header = struct.unpack_from("<H", data, at)[0]
        end = min(at + (header & 0x0FFF) + 3, len(data))
        at += 2
        chunk = bytearray()
        if not header & 0x8000:  # stored as is
            chunk += data[at : at + 4096]
            at = end
        else:
            while at < end:
                flags = data[at]
                at += 1
                for bit in range(8):
                    if at >= end:
                        break
                    if not flags >> bit & 1:
                        chunk.append(data[at])
                        at += 1
                        continue
                    token = struct.unpack_from("<H", data, at)[0]
                    at += 2
                    count = max((len(chunk) - 1).bit_length(), 4)
                    length = (token & (0xFFFF >> count)) + 3
                    offset = (token >> (16 - count)) + 1
                    if offset > len(chunk):
                        raise ValueError("a copy token reaches before the chunk")
                    for _ in range(length):
                        chunk.append(chunk[-offset])
        out += chunk
        if len(out) > _LIMIT:
            raise ValueError("a container decompresses past the limit")
    return bytes(out)


def module_offsets(directory: bytes) -> dict[str, int]:
    """Each module's stream name and where its compressed source starts, from ``dir``."""
    out: dict[str, int] = {}
    at, name = 0, None
    while at + 6 <= len(directory):
        kind, size = struct.unpack_from("<HI", directory, at)
        if kind == 0x0009:  # PROJECTVERSION: its size field says 4, it holds 6
            size = 6
        body = directory[at + 6 : at + 6 + size]
        if kind == 0x001A:  # MODULESTREAMNAME (MBCS)
            name = body.decode("latin-1")
        elif kind == 0x0031 and name is not None and len(body) == 4:  # MODULEOFFSET
            out[name] = struct.unpack("<I", body)[0]
        at += 6 + size
    return out


def texts(data: bytes) -> list[tuple[str, bytes]]:
    """Every stream as stored, ``dir`` and each module's source decompressed."""
    cf = CompoundFile(data)
    out = list(cf.streams.items())
    storage = next(
        (p.rpartition("/")[0] for p in cf.streams if p.rpartition("/")[2] == "dir"), None
    )
    if storage is None:
        return out
    directory = decompress(cf.streams[f"{storage}/dir"])
    out.append((f"{storage}/dir (decompressed)", directory))
    for name, offset in module_offsets(directory).items():
        stream = cf.streams.get(f"{storage}/{name}")
        if stream is not None:
            out.append((f"{storage}/{name} (source)", decompress(stream[offset:])))
    return out
