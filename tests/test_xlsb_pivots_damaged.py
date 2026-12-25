"""Pivot tables, their caches and slicers of a binary workbook, cut short and altered.

The records come from the files Excel saved (``tests/files/binary_pivots.tar.xz``): of every kind
that is converted, the first in the smallest parts that hold it. Each reads, or is refused as a
package is, within the watchdog's memory and time.
"""

from __future__ import annotations

import functools
import io
import re
import struct
import zipfile
from pathlib import Path

import pytest
from capture.archives import folder

import xlio
from tests import biff12 as b
from tests.watchdog import bounded
from xlio import PackageError
from xlio._binary._pivots import Selection, _Cache, _Table, records_xml
from xlio._binary._records import records
from xlio._binary._slicers import BookLists, SheetLists, _SlicerCache, _Slicers

FILES_OF = Path(__file__).with_name("files")
FILES = folder(FILES_OF / "binary_pivots")
KINDS = {
    "pivotTables": _Table.KINDS, "pivotCacheDefinition": _Cache.KINDS,
    "pivotCacheRecords": frozenset({193, 194, 33, 34, *range(20, 27)}),
    "slicerCaches": _SlicerCache.KINDS, "slicers": _Slicers.KINDS,
    "workbook": BookLists.KINDS, "worksheets": SheetLists.KINDS | Selection.KINDS,
}  # fmt: skip
"""What a part's name holds -> the records converted in such parts, by number."""
UNSEEN = {
    "pivotTables": set(), "pivotCacheDefinition": {27, 29, 32, 5113}, "pivotCacheRecords": set(),
    "slicerCaches": set(), "slicers": set(),
    "workbook": {1113, 1114, 1133, 1134, 2080, 2081, 2082},
    "worksheets": {247, 248, 249, 250, 251, 252, 307, 308, 382, 383},
}  # fmt: skip
"""Those no file Excel saved holds."""
SHARES = 4


def split(data: bytes) -> list[tuple[int, bytes]]:
    return list(records(io.BytesIO(data), "part"))


def sort_of(part: str) -> str:
    return next((name for name in KINDS if name in part), "")


@functools.cache
def parts_of(name: str) -> dict[str, bytes]:
    """A twin's parts: of the pivot tables' archive, or of another suite's by ``suite/name``."""
    suite, _, book = name.rpartition("/")
    path = folder(FILES_OF / suite) / book if suite else FILES / book
    with zipfile.ZipFile(path) as z:
        return {n: z.read(n) for n in z.namelist()}


@functools.cache
def chosen() -> list[tuple[str, str, int]]:
    """A record of each kind: its file, its part, its place in it."""
    held = sorted(
        (len(data), path.name, part)
        for path in FILES.glob("*.xlsb")
        for part, data in parts_of(path.name).items()
        if part.endswith(".bin") and sort_of(part)
    )
    out = []
    met: set[tuple[str, int]] = set()
    for _, name, part in held:
        sort = sort_of(part)
        for k, (kind, _) in enumerate(split(parts_of(name)[part])):
            if kind in KINDS[sort] and (sort, kind) not in met:
                met.add((sort, kind))
                out.append((name, part, k))
    return out


def read_all(parts: dict[str, bytes]) -> xlio.Workbook:
    """Everything the workbook says of pivot tables, slicers and timelines."""
    wb = xlio.open(io.BytesIO(b.packed(parts)), limits=xlio.ReadLimits.UNTRUSTED)
    _ = wb.unparsed, wb.slicer_caches, wb.timeline_caches
    for sheet in wb.sheets:
        _ = sheet.unparsed, sheet.views, sheet.slicers, sheet.timelines
        for table in sheet.pivot_tables:
            if table.cache is not None:
                for _ in table.cache.records():
                    pass
    return wb


def outcome(parts: dict[str, bytes], part: str, held: list[tuple[int, bytes]]) -> str:
    try:
        read_all({**parts, part: b"".join(b.record(*r) for r in held)})
    except PackageError:
        return "refused"
    return "read"


def test_every_record_converted_is_among_them():
    met: dict[str, set[int]] = {name: set() for name in KINDS}
    for name, part, k in chosen():
        met[sort_of(part)].add(split(parts_of(name)[part])[k][0])
    assert {name: set(KINDS[name]) - met[name] for name in KINDS} == UNSEEN


@pytest.mark.parametrize("share", range(SHARES))
@bounded
def test_a_record_cut_short_or_emptied(share):
    refused = 0
    for name, part, k in chosen()[share::SHARES]:
        parts = parts_of(name)
        held = split(parts[part])
        kind, data = held[k]
        for size in range(len(data)):
            changed = [*held[:k], (kind, data[:size]), *held[k + 1 :]]
            refused += outcome(parts, part, changed) == "refused"
    assert refused


@pytest.mark.parametrize("share", range(SHARES))
@bounded
def test_a_record_with_a_byte_altered(share):
    for name, part, k in chosen()[share::SHARES]:
        parts = parts_of(name)
        held = split(parts[part])
        kind, data = held[k]
        for at in range(min(len(data), 96)):
            for value in {0x00, 0x7F, 0xFF, data[at] ^ 0x01, data[at] ^ 0x80} - {data[at]}:
                altered = data[:at] + bytes([value]) + data[at + 1 :]
                outcome(parts, part, [*held[:k], (kind, altered), *held[k + 1 :]])


@pytest.mark.parametrize("share", range(SHARES))
@bounded
def test_a_record_left_out_given_twice_or_of_another_type(share):
    for name, part, k in chosen()[share::SHARES]:
        parts = parts_of(name)
        held = split(parts[part])
        kind, data = held[k]
        for instead in (
            [], [held[k]] * 2, [(kind ^ 1, data)], [(kind + 1, data)], [(35, data)],
            [(36, b"")], [(16_383, data)],
        ):  # fmt: skip
            outcome(parts, part, [*held[:k], *instead, *held[k + 1 :]])


@bounded
def test_a_part_cut_short_is_refused():
    met = set()
    for name, part, _ in chosen():
        sort = sort_of(part)
        if sort in met or sort in ("workbook", "worksheets"):
            continue
        met.add(sort)
        parts = parts_of(name)
        held = split(parts[part])
        for k in range(len(held)):
            assert outcome(parts, part, held[:k]) == "refused", (sort, k)
    assert len(met) == 5


@bounded
def test_counts_a_record_only_claims_cost_nothing():
    """A run of items, a line's places, an axis: billions claimed, a few bytes there."""
    most = struct.pack("<I", 0xFFFFFFFF)
    claims = {191: b"\x01\0" + most, 299: most, 309: most, 1085: most, 1102: most, 193: most}
    seen = set()
    for name, part, k in chosen():
        parts = parts_of(name)
        held = split(parts[part])
        kind = held[k][0]
        if kind in claims:
            seen.add(kind)
            outcome(parts, part, [*held[:k], (kind, claims[kind]), *held[k + 1 :]])
    assert seen == set(claims)


@bounded
def test_records_of_a_cache_are_read_in_little_memory():
    """A million records, streamed."""
    one = (33, struct.pack("<I", 3))

    def many():
        yield 193, struct.pack("<I", 1_000_000)
        for _ in range(1_000_000):
            yield one
        yield 194, b""

    size = sum(len(piece) for piece in records_xml(many(), "part", [26]))
    assert size > 17_000_000


@bounded
def test_long_names_cost_nothing_until_a_formula_writes_them():
    """Two thousand names of a long item, in a field of a long name; and more than there can be."""
    field = struct.pack("<BBIhiiI", 4, 0, 0, 0, 0, 0, 0) + b.text("f" * 32_000)
    item = b.text("i" * 32_000)
    tokens = b"\x18\x1d" + struct.pack("<I", 0)
    pair = [(255, struct.pack("<iBB", -1, 1, 0)), (257, b""), (259, struct.pack("<Bii", 0, 0, 0)),
            (260, b""), (258, b""), (256, b"")]  # fmt: skip

    def made(names: int) -> str:
        held = [
            (179, first), (181, b"\1\0\0\0"), (183, field), (189, struct.pack("<HI", 0x0B, 1)),
            (24, item), (190, b""), (184, b""), (182, b""), (243, b"\1\0\0\0"),
            (245, b"\xff" * 4 + b.formula(tokens)), (253, b""), *pair * names, (254, b""),
            (246, b""), (244, b""), (180, b""),
        ]  # fmt: skip
        formula = "calc_items-c_subfn.xlsb"
        parts = {**parts_of(formula)}
        part = "xl/pivotCache/pivotCacheDefinition1.bin"
        parts[part] = b"".join(b.record(*r) for r in held)
        wb = xlio.open(io.BytesIO(b.packed(parts)))
        return wb.parts.read(part.replace(".bin", ".xml")).decode()

    held = split(parts_of("calc_items-c_subfn.xlsb")["xl/pivotCache/pivotCacheDefinition1.bin"])
    first = next(data for kind, data in held if kind == 179)
    assert f'formula="{"f" * 32_000}[{"i" * 32_000}]"' in made(2_000)
    with pytest.raises(PackageError, match="more names"):
        made(2_731)


def test_a_records_values_must_match_the_cache():
    held = [(193, struct.pack("<I", 1)), (33, struct.pack("<II", 3, 4)), (194, b"")]
    with pytest.raises(PackageError, match="longer than its fields"):
        "".join(records_xml(iter(held), "part", [26]))


def test_no_part_names_who_refreshed_a_cache_but_as_the_captures_do():
    """In any part: an account's name would be a text of a record like any other."""
    for path in FILES.glob("*.xlsb"):
        for part, data in parts_of(path.name).items():
            if "pivotCacheDefinition" in part and part.endswith(".bin"):
                (body,) = [d for kind, d in split(data) if kind == 179]
                texts = re.findall(r"[\x20-\x7e]{3,}", body.decode("utf-16-le", "replace"))
                texts += re.findall(r"[\x20-\x7e]{3,}", body[1:].decode("utf-16-le", "replace"))
                assert {t for t in texts if not t.startswith("rId")} <= {"user"}, path.name


def _header(link: str) -> bytes:
    """A later version's header that names a relationship."""
    return struct.pack("<IH", 8, len(link)) + link.encode("utf-16-le")


def _one(kind: int, data: bytes, last: int) -> list[tuple[int, bytes]]:
    return [(kind, data), (last, b"")]


_LATER = (35, b"\2\x0e\0\0")
_AREA = [
    (247, struct.pack("<iBBH", -1, 2, 0b1100_0001, 0) + b.box(0, 1, 0, 1)),
    (249, b"\1\0\0\0"), (251, struct.pack("<IIHB", 0, 1, 2, 1)), *_one(382, b"\0\0\0\0", 383),
    (252, b""), (250, b""), (248, b""),
]  # fmt: skip
_SELECTED = struct.pack("<IBB8IH", 3, 0b1110, 1, 1, 2, 3, 4, 5, 6, 7, 8, 1) + b.text("rId1")
_GONE = struct.pack("<HI", 0, 0)
MADE = {
    "selection": ("xl/worksheets/sheet2.bin", 137, [(307, _SELECTED), *_AREA, (308, b"")]),
    "items": ("xl/pivotCache/pivotCacheDefinition1.bin", 189, [
        (27, _GONE), (29, b"\1" + _GONE), (32, struct.pack("<HHBBBB", 2024, 2, 3, 4, 5, 6) + _GONE),
    ]),
    "needed": ("xl/pivotCache/pivotCacheDefinition1.bin", 244, [
        _LATER, (5111, b""), (5113, b"\0" * 4 + b.text("Something")), (5112, b""), (36, b""),
    ]),
    "slicer pivots": ("xl/workbook.bin", 157, [
        _LATER, (1113, b""), *_one(1133, _header("rId1") + b"\7\0\0\0", 1134), (1114, b""),
        (36, b""),
    ]),
    "timeline pivots": ("xl/workbook.bin", 157, [
        _LATER, (2080, b""), (2082, _header("rId1") + b"\7\0\0\0"), (2081, b""), (36, b""),
    ]),
}  # fmt: skip
"""The records no file Excel saved holds, as [MS-XLSB] describes them: their part, the record they
follow, and they."""


def test_the_records_made_are_those_no_file_holds():
    made: dict[str, set[int]] = {name: set() for name in KINDS}
    for part, _, held in MADE.values():
        made[sort_of(part)] |= {kind for kind, _ in held} - {35, 36, 5111, 5112}
    assert made == UNSEEN


@pytest.mark.parametrize("name", MADE)
@bounded
def test_a_record_made_cut_short_altered_or_out_of_its_place(name):
    parts = parts_of("calc_items-c_subfn.xlsb")
    part, after, held = MADE[name]
    before = split(parts[part])
    at = 1 + next(k for k, (kind, _) in enumerate(before) if kind == after)

    def tried(records: list[tuple[int, bytes]]) -> str:
        return outcome(parts, part, [*before[:at], *records, *before[at:]])

    assert tried(held) == "read"
    refused = 0
    for k, (kind, data) in enumerate(held):
        for size in range(len(data)):
            refused += tried([*held[:k], (kind, data[:size]), *held[k + 1 :]]) == "refused"
            for value in {0x00, 0x7F, 0xFF, data[size] ^ 0x01, data[size] ^ 0x80} - {data[size]}:
                altered = data[:size] + bytes([value]) + data[size + 1 :]
                tried([*held[:k], (kind, altered), *held[k + 1 :]])
        tried([*held[:k], *held[k + 1 :]])
        tried([*held[: k + 1], *held[k:]])
    assert refused
