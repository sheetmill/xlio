"""Removing a pivot table, as Excel's Clear All over its whole range does (capture
``pivot_remove``, both platforms)."""

from __future__ import annotations

import io
import re
import xml.etree.ElementTree as ET
import zipfile
from typing import Any

import pytest
from capture import pivot_remove

import xlio
import xlio.edit
from tests.test_pivot_refresh import CAPTURES, _rows

_ID = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}id"


def _removed(data: bytes, *names: str, sheet: str = "Pivot") -> bytes:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        for name in names:
            package.sheet(sheet)._remove_pivot_table(name)
        package.save_to(out)
    return out.getvalue()


def _kinds(names: Any) -> list[str]:
    """The parts of pivot tables, caches, slicers, timelines and their drawings, unnumbered."""
    return sorted(
        re.sub(r"\d+(?=\.xml)", "", n) for n in names
        if re.search(r"(pivotTables|pivotCache|slicers|slicerCaches|timelines|timelineCaches|"
                     r"drawings)/[^/]+\.xml$", n)
    )  # fmt: skip


def _connections(parts: dict[str, bytes]) -> list[tuple[str, list[str]]]:
    """Each slicer's or timeline's cache: its name and the tables it filters."""
    out = []
    for name, data in parts.items():
        if re.search(r"(slicer|timeline)Caches/", name) and not name.endswith(".rels"):
            root = ET.fromstring(data)
            tables = [e.get("name", "") for e in root.iter() if e.tag.endswith("}pivotTable")]
            holders = [e for e in root.iter() if e.tag.endswith("}pivotTables")]
            assert len(holders) == bool(tables)
            out.append((root.get("name", ""), tables))
    return sorted(out)


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_remove.CASES))
def test_the_table_its_cache_and_its_connections_go(case, platform):
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    rows = _rows(folder / "pivot_remove.tsv", case)
    ours = _removed(pivot_remove._base(case), "pt")
    with zipfile.ZipFile(io.BytesIO(ours)) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    excel = {r[1]: re.sub(r"^<\?xml.*?\?>\s*(\\r\\n)?", "", r[2]).encode()
             for r in rows if r[0] == "part"}  # fmt: skip
    assert _kinds(parts) == _kinds(r[1] for r in rows if r[0] == "name")
    assert _connections(parts) == _connections(excel)
    book, theirs = ET.fromstring(parts["xl/workbook.xml"]), ET.fromstring(excel["xl/workbook.xml"])
    for tag in ("pivotCache", "definedName"):
        found = [[e.get("name") for e in b.iter() if e.tag.endswith("}" + tag)]
                 for b in (book, theirs)]  # fmt: skip
        assert found[0] == found[1]
    assert len([e for e in book if e.tag.endswith("}pivotCaches")]) == len(
        [e for e in theirs if e.tag.endswith("}pivotCaches")])  # fmt: skip
    rels = parts["xl/_rels/workbook.xml.rels"].decode()
    ids = re.findall(r'Id="([^"]+)"', rels)
    assert all(e.get(_ID) in ids for e in book.iter() if e.tag.endswith("}pivotCache"))

    def sheet(data: bytes) -> tuple[Any, ...]:
        with xlio.open(io.BytesIO(data)) as reading:
            s = reading["Pivot"]
            return (
                [(c.row, c.column, c.value) for c in s.cells() if c.value is not None],
                list(s.merges), [v.sqref for v in s.data_validations], len(s.hyperlinks),
                [str(f.sqref) for f in s.conditional_formats], len(s.comments), len(s.slicers),
                len(s.timelines), len(s.pivot_tables),
            )  # fmt: skip

    part = next(n for n in excel if n.startswith("xl/worksheets/") and "sheetData" in
                excel[n].decode() and n == _part_of(ours, "Pivot"))  # fmt: skip
    root = ET.fromstring(excel[part])

    def inner(tag: str) -> list[ET.Element]:
        return [e for e in root.iter() if e.tag.endswith("}" + tag)]

    got = sheet(ours)
    values = [tuple(reversed([int(v) for v in r[1].rpartition("!")[2].split(",")]))
              for r in rows if r[0] == "cell" and r[1].startswith("Pivot!")
              and not r[2].startswith("None")]  # fmt: skip
    assert [c[:2] for c in got[0]] == sorted(values)
    assert len(got[1]) == len(inner("mergeCell"))
    assert got[2] == [e.get("sqref") for e in inner("dataValidation")]
    assert got[3] == len(inner("hyperlink"))
    assert got[4] == [e.get("sqref") for e in inner("conditionalFormatting")]
    assert got[5] == len(inner("legacyDrawing"))
    before = sheet(pivot_remove._base(case))
    assert got[6:] == (*before[6:8], before[8] - 1)  # the slicers and timelines stay


def _part_of(data: bytes, sheet: str) -> str:
    with xlio.open(io.BytesIO(data)) as book:
        return str(book[sheet].part)


def test_both_tables_of_a_cache_removed_at_once_take_it_along():
    data = _removed(pivot_remove._base("shared"), "PT", "PT2")
    with xlio.open(io.BytesIO(data)) as book:
        assert all(not s.pivot_tables for s in book)
        assert not [n for n in book.parts if "pivot" in n]
        assert b"pivotCaches" not in book.parts.read("xl/workbook.xml")


def test_a_table_unknown_or_removed_already():
    with xlio.edit.open(io.BytesIO(pivot_remove._base("alone"))) as package:
        sheet = package.sheet("Pivot")
        with pytest.raises(KeyError):
            sheet._remove_pivot_table("Nope")
        sheet._remove_pivot_table("PT")
        with pytest.raises(KeyError):
            sheet._remove_pivot_table("PT")
