"""The scan of committed workbooks reads VBA projects decompressed (``capture/vba.py``).

A VBA project keeps its ``dir`` stream and module sources compressed ([MS-OVBA] 2.4.1): a flag
byte goes before every eight tokens, so a path split by one escapes a search of the stored
bytes. These tests build such a project here, a compound file with a ``dir`` stream naming a
module and the module's source, each hiding a home-directory path, and check that the stored
bytes do not show it while the scan does.
"""

from __future__ import annotations

import io
import struct
import zipfile

import pytest
from capture import vba
from capture.paths import HOME_PATH, login_pattern

from tests.test_patch import problems

_END, _FREE, _FAT, _NONE = 0xFFFFFFFE, 0xFFFFFFFF, 0xFFFFFFFD, 0xFFFFFFFF


def compress(data: bytes) -> bytes:
    """A compressed container holding ``data``: valid, if not small.

    A piece of 4,096 bytes is stored as is (literal tokens would pass a chunk's 4,098 bytes); a
    last, shorter one in literal tokens, a flag byte before every eight.
    """
    out = bytearray(b"\x01")
    for at in range(0, len(data), 4096):
        piece = data[at : at + 4096]
        body = b"".join(b"\x00" + piece[k : k + 8] for k in range(0, len(piece), 8))
        if len(body) + 2 > 4098:
            out += struct.pack("<H", 0x3FFF) + piece.ljust(4096, b"\x00")
        else:
            out += struct.pack("<H", 0xB000 | (len(body) + 2 - 3)) + body
    return bytes(out)


def record(kind: int, body: bytes) -> bytes:
    return struct.pack("<HI", kind, len(body)) + body


def compound(streams: dict[str, bytes]) -> bytes:
    """A version-3 compound file: ``PROJECT`` at the root, ``VBA/dir`` and ``VBA/<module>``.

    Streams under 4,096 bytes go in the mini stream, as in a project Excel saves.
    """
    names = list(streams)
    sectors: list[bytes] = []
    fat: list[int] = []

    def chain(data: bytes) -> int:
        if not data:
            return _END
        start = len(sectors)
        pieces = [data[k : k + 512].ljust(512, b"\x00") for k in range(0, len(data), 512)]
        for k, piece in enumerate(pieces):
            sectors.append(piece)
            fat.append(start + k + 1 if k + 1 < len(pieces) else _END)
        return start

    sectors.append(b"")  # the FAT, written last
    fat.append(_FAT)
    mini = bytearray()
    mini_fat: list[int] = []
    starts: dict[str, int] = {}
    for name in names:
        data = streams[name]
        if len(data) < 4096:
            first = len(mini) // 64
            count = (len(data) + 63) // 64
            mini += data.ljust(count * 64, b"\x00")
            mini_fat += [first + k + 1 if k + 1 < count else _END for k in range(count)]
            starts[name] = first
    big = {n: chain(d) for n, d in streams.items() if len(d) >= 4096}
    starts.update(big)
    mini_fat_start = chain(b"".join(struct.pack("<I", v) for v in mini_fat))
    mini_start = chain(bytes(mini))
    entries = [("Root Entry", 5, _NONE, _NONE, 1, mini_start, len(mini)),
               ("VBA", 1, _NONE, 4, 2, 0, 0)]  # fmt: skip
    module = next(n for n in names if n.startswith("VBA/") and n != "VBA/dir")
    entries.append(("dir", 2, _NONE, 3, _NONE, starts["VBA/dir"], len(streams["VBA/dir"])))
    entries.append((module[4:], 2, _NONE, _NONE, _NONE, starts[module], len(streams[module])))
    entries.append(("PROJECT", 2, _NONE, _NONE, _NONE, starts["PROJECT"], len(streams["PROJECT"])))
    directory = b""
    for name, kind, left, right, child, start, size in entries:
        encoded = (name + "\x00").encode("utf-16-le")
        directory += (encoded.ljust(64, b"\x00") + struct.pack("<HBB", len(encoded), kind, 1)
                      + struct.pack("<III", left, right, child) + bytes(36)
                      + struct.pack("<IQ", start, size))  # fmt: skip
    dir_start = chain(directory)
    sectors[0] = b"".join(struct.pack("<I", v) for v in fat).ljust(512, b"\xff")
    assert len(fat) <= 128
    header = (vba.SIGNATURE + bytes(16) + struct.pack("<HHHHH", 0x3E, 3, 0xFFFE, 9, 6) + bytes(6)
              + struct.pack("<IIIIIIII", 0, 1, dir_start, 0, 4096, mini_fat_start,
                            1 if mini_fat else 0, _END) + struct.pack("<I", 0)
              + struct.pack("<I", 0) + struct.pack("<108I", *[_FREE] * 108))  # fmt: skip
    return header + b"".join(sectors)


PATH = b"*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#/Users/someone/Library/stdole2.tlb"
SOURCE = b'Attribute VB_Name = "Fixture"\r\n\' kept from /home/someone/work\r\n'


def project(module_size: int = 0) -> bytes:
    directory = (record(0x0001, struct.pack("<I", 3)) + record(0x0009, b"\x00" * 4)[:6]
                 + b"\x00" * 6 + record(0x000D, b"x" + PATH)
                 + record(0x001A, b"Fixture") + record(0x0031, struct.pack("<I", 10)))  # fmt: skip
    source = b"' padding\r\n" * module_size + SOURCE  # the path in the last, compressed piece
    return compound({
        "PROJECT": b'ID="{00000000-0000-0000-0000-000000000000}"\r\nModule=Fixture\r\n',
        "VBA/dir": compress(directory),
        "VBA/Fixture": b"\x00" * 10 + compress(source),
    })  # fmt: skip


def workbook(bin_: bytes) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as z:
        z.writestr("xl/workbook.xml", "<workbook/>")
        z.writestr("xl/vbaProject.bin", bin_)
    return out.getvalue()


def test_decompression_follows_copy_tokens():
    # "abc", then a copy of 6 bytes from 3 back: token (3 - 1) << 12 | (6 - 3)
    chunk = b"\x08abc" + struct.pack("<H", (2 << 12) | 3)
    container = b"\x01" + struct.pack("<H", 0xB000 | (len(chunk) + 2 - 3)) + chunk
    assert vba.decompress(container) == b"abcabcabc"
    assert vba.decompress(compress(b"x" * 5000)) == b"x" * 5000


@pytest.mark.parametrize("module_size", [0, 600], ids=["mini stream", "regular sectors"])
def test_a_path_hidden_by_compression_is_found(module_size):
    data = project(module_size)
    assert not HOME_PATH.search(data)  # split by the flag bytes: the stored bytes miss it
    texts = dict(vba.texts(data))
    assert PATH in texts["VBA/dir (decompressed)"]
    assert texts["VBA/Fixture (source)"].endswith(SOURCE)
    found = problems(workbook(data))
    assert "xl/vbaProject.bin VBA/dir (decompressed): a home-directory path" in found
    assert "xl/vbaProject.bin VBA/Fixture (source): a home-directory path" in found


def test_a_login_name_is_found_in_either_encoding():
    pattern = login_pattern("someone")
    assert pattern is not None
    assert pattern.search(b"C:\\x\\SomeOne\\y")
    assert pattern.search("someone".encode("utf-16-le"))
    assert login_pattern("runner") is None
    assert login_pattern("ab") is None
