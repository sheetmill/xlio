"""Pivot tables of a binary workbook: what no file of Excel's holds, made from those that do.

The files are ``tests/files/binary_pivots.tar.xz``'s, with a record changed or put in, as [MS-XLSB]
describes it; and what is not read is listed.
"""

from __future__ import annotations

import io
import struct

import pytest

import xlio
from tests import biff12 as b
from tests.test_xlsb_pivots_damaged import parts_of, read_all, split
from xlio import PackageError
from xlio._binary._pivots import cache_xml, field_forms, named, table_xml

TABLE = "xl/pivotTables/pivotTable1.bin"
CACHE = "xl/pivotCache/pivotCacheDefinition1.bin"
PLAIN = "calc_items-c_subfn.xlsb"
LATER = b.record(35, b"\2\x0e\0\0")
HEADER = b"\0" * 4
SPACES = {
    "x14": "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main",
    "m": "http://schemas.openxmlformats.org/spreadsheetml/2006/main",
    "r": "http://schemas.openxmlformats.org/officeDocument/2006/relationships",
}


def changed(part: str, name: str = PLAIN, *, after: int | None = None, held: bytes = b"",
            **replaced: bytes) -> dict[str, bytes]:  # fmt: skip
    """A workbook's parts: ``held`` after the first record ``after``, record ``r179`` replaced."""
    parts = dict(parts_of(name))
    out = []
    done = False
    for kind, data in split(parts[part]):
        out.append(b.record(kind, replaced.pop(f"r{kind}", data)))
        if kind == after and not done:
            out.append(held)
            done = True
    assert not replaced
    parts[part] = b"".join(out)
    return parts


def first(part: str, kind: int, name: str = PLAIN) -> bytes:
    return next(data for k, data in split(parts_of(name)[part]) if k == kind)


def table(parts: dict[str, bytes]) -> xlio.PivotTable:
    return next(t for s in read_all(parts) for t in s.pivot_tables)


def element(parts: dict[str, bytes], part: str, path: str):
    root = read_all(parts).parts.xml(part.replace(".bin", ".xml"))
    return root.find(path, SPACES)


def test_what_is_selected_of_a_pivot_table():
    data = struct.pack("<IBB", 3, 0b1110, 1) + struct.pack("<8I", 1, 2, 3, 4, 5, 6, 7, 8)
    data += struct.pack("<H", 1) + b.text("rId1")
    area = b.record(247, struct.pack("<iBBH", -1, 2, 0b10000001, 0)) + b.record(248)
    held = b.record(307, data) + area + b.record(308)
    parts = changed("xl/worksheets/sheet2.bin", after=137, held=held)
    found = element(parts, "xl/worksheets/sheet2.bin", "m:sheetViews/m:sheetView/m:pivotSelection")
    link = found.attrib.pop("{" + SPACES["r"] + "}id")
    assert (link, dict(found.attrib)) == ("rId1", {
        "showHeader": "1", "data": "1", "extendable": "1", "axis": "axisRow", "dimension": "1",
        "start": "2", "min": "3", "max": "4", "activeRow": "5", "activeCol": "6",
        "previousRow": "7", "previousCol": "8", "click": "1",
    })  # fmt: skip
    assert found.find("m:pivotArea", SPACES).get("type") == "data"


def test_a_cache_that_refreshes_itself_and_says_what_it_needs():
    held = LATER + b.record(5132, HEADER + b"\1") + b.record(36)
    held += LATER + b.record(5111) + b.record(5113, HEADER + b.text("Something"))
    held += b.record(5112) + b.record(36)
    parts = changed(CACHE, after=244, held=held)
    cache = table(parts).cache
    assert cache.auto_refresh
    assert "requiredFeature>Something<" in "".join(
        read_all(parts).parts.read(CACHE.replace(".bin", ".xml")).decode()
    )


def test_a_cache_of_a_connection():
    parts = changed(CACHE, r185=struct.pack("<II", 1, 7))
    assert table(parts).cache.source.type == "external"
    assert element(parts, CACHE, "m:cacheSource").get("connectionId") == "7"


def test_a_data_models_parts_are_listed_as_not_read():
    held = b.record(195, b"\1\0\0\0") + b.record(197, b"any") + b.record(198) + b.record(196)
    found = table(changed(CACHE, after=182, held=held)).cache
    assert "pivotCacheDefinition/cacheHierarchies" in [u.path for u in found.unparsed]
    held = b.record(316) + b.record(318, b"any") + b.record(319) + b.record(317)
    found = table(changed(TABLE, after=313, held=held))
    assert "pivotTableDefinition/pivotHierarchies" in [u.path for u in found.unparsed]


def test_a_later_version_s_record_is_listed_as_an_extension():
    held = b.record(35, b"\2\x7f\0\0") + b.record(16_000, b"any") + b.record(36)
    paths = [u.path for u in table(changed(TABLE, after=313, held=held)).unparsed]
    assert paths.count("pivotTableDefinition/extLst") == 2  # Excel's own, and this one


def test_a_formula_that_names_what_is_not_there():
    name = first(CACHE, 255, "calc-win2_w_show.xlsb")
    parts = changed(CACHE, "calc-win2_w_show.xlsb", r255=name[:5] + b"\1")
    assert [f.formula for f in table(parts).cache.fields if f.formula] == ["#NAME?*Qty"]
    parts = changed(CACHE, "calc-win2_w_show.xlsb", r255=struct.pack("<iBB", 99, 1, 0))
    with pytest.raises(PackageError, match="names field 99"):
        table(parts)
    parts = changed(CACHE, r259=struct.pack("<Bii", 0, 1, 99))
    with pytest.raises(PackageError, match="names item 99"):
        table(parts)


def test_a_cells_formula_names_no_field():
    tokens = b"\x18\x1d" + struct.pack("<I", 0)
    data = b.package(b.sheet(b.row(0) + b.computed(0, 1.0, tokens)))
    with xlio.open(io.BytesIO(data)) as wb, pytest.raises(PackageError, match="pivot table"):
        list(wb[0].cells())


@pytest.mark.parametrize(
    ("name", "shown"),
    [("Qty", "Qty"), ("a.b", "a.b"), ("A1", "A1"), ("\u00c9t\u00e9", "\u00c9t\u00e9"), ("_c", "_c"),
     ("Unit Price", "'Unit Price'"), ("1st", "'1st'"), ("It's", "'It''s'"), ("true", "'true'"),
     ("", "''"), ("a-b", "'a-b'")],
)  # fmt: skip
def test_a_name_in_a_pivot_formula(name, shown):
    assert named(name) == shown


def test_items_after_a_formula_that_waits_for_its_names():
    """A calculated field's element is whole whichever record comes after its names."""
    parts = parts_of("calc-win2_w_show.xlsb")
    records = split(parts[CACHE])
    assert 26 not in field_forms(iter(records), "part")[-1:]
    fields = [k for k, (kind, _) in enumerate(records) if kind == 183]
    assert len(field_forms(iter(records), "part")) == len(fields) - 1  # not the calculated one


def test_a_part_with_nothing_in_it_is_refused():
    for make in (
        lambda: table_xml(iter(()), "part"),
        lambda: cache_xml(lambda: iter(()), "part", lambda *_: ""),
    ):
        with pytest.raises(PackageError, match="ends before"):
            "".join(make())


def test_a_table_of_a_query_names_the_query_it_does_not_read():
    folder = "xl/tables/"
    parts = dict(parts_of("binary/excel_tables.xlsb"))
    name = next(n for n in parts if n.startswith(folder) and n.endswith(".bin"))
    parts["xl/queryTables/queryTable1.bin"] = b.record(447, b"any")
    parts[f"{folder}_rels/{name.removeprefix(folder)}.rels"] = b.related(
        ("rId1", "queryTable", "../queryTables/queryTable1.bin")
    )
    wb = read_all(parts)
    assert "table/queryTable" in [u.path for s in wb for t in s.tables for u in t.unparsed]
