"""Errors written as Excel writes them: ``#VALUE!`` with a rich value behind ``vm``.

The parts and their order are Excel's own (``tests/files/excel/handmade.xlsx``, and the records
``capture/errors_probe.py`` writes); what each record reads as is capture ``error_kinds``. A part
the file already holds keeps every byte it had but its counts and the elements appended.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import pytest

import xlio
from tests.test_read import package

E = xlio.ErrorCode
FILES = Path(__file__).with_name("files")


def written(tmp_path: Path, data: bytes, cells: dict, **kw: object) -> dict[str, bytes]:
    src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    src.write_bytes(data)
    xlio.patch(src, out, cells={"Data": cells}, **kw)  # type: ignore[arg-type]
    with zipfile.ZipFile(out) as z:
        return {n: z.read(n) for n in z.namelist()}


def values(parts: dict[str, bytes], sheet: str = "Data") -> dict[tuple[int, int], object]:
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        for name, data in parts.items():
            z.writestr(name, data)
    with xlio.open(io.BytesIO(buf.getvalue())) as wb:
        return {(c.row, c.column): c.value for c in wb[sheet].cells()}


def test_a_file_without_rich_values_gains_the_parts(tmp_path):
    cells = {(1, 1): xlio.CellEdit(None, E.SPILL), (1, 2): xlio.CellEdit(None, E.CALC),
             (1, 3): xlio.CellEdit(None, E.SPILL), (1, 4): xlio.CellEdit(None, E.NA),
             (1, 5): xlio.CellEdit(None, E.PYTHON)}  # fmt: skip
    parts = written(tmp_path, package('<row r="1"><c r="A1"><v>1</v></c></row>'), cells)
    sheet = parts["xl/worksheets/sheet1.xml"].decode()
    assert '<c r="A1" t="e" vm="1"><v>#VALUE!</v></c>' in sheet
    assert '<c r="C1" t="e" vm="1"><v>#VALUE!</v></c>' in sheet  # one record a pair
    assert '<c r="D1" t="e"><v>#N/A</v></c>' in sheet
    assert b'count="3"><rv s="0"><v>8</v><v>0</v></rv><rv s="0"><v>13</v><v>0</v></rv>' \
        b'<rv s="0"><v>18</v><v>1</v></rv>' in parts["xl/richData/rdrichvalue.xml"]  # fmt: skip
    meta = parts["xl/metadata.xml"]
    assert meta.count(b"<xlrd:rvb") == 3
    assert b'<valueMetadata count="3"><bk><rc t="1" v="0"/></bk>' in meta
    rels, types = parts["xl/_rels/workbook.xml.rels"], parts["[Content_Types].xml"]
    for target in (b"metadata.xml", b"richData/rdrichvalue.xml",
                   b"richData/rdrichvaluestructure.xml",
                   b"richData/rdRichValueTypes.xml"):  # fmt: skip
        assert b'Target="' + target + b'"' in rels
        assert b'PartName="/xl/' + target + b'"' in types
    assert values(parts) == {(1, 1): E.SPILL, (1, 2): E.CALC, (1, 3): E.SPILL, (1, 4): E.NA,
                             (1, 5): E.PYTHON}  # fmt: skip


def test_errors_read_from_rich_values_are_written_back_as_themselves(tmp_path):
    pairs = [E("#VALUE!", 1), E("#VALUE!", 17), E("#CALC!", 15), E("#UNKNOWN!", 19), E.BUSY,
             E.TIMEOUT, E.FIELD, E.BLOCKED, E.CONNECT, E.UNKNOWN]  # fmt: skip
    cells = {(1, k): xlio.CellEdit(None, e) for k, e in enumerate(pairs, start=1)}
    parts = written(tmp_path, package('<row r="1"><c r="A1"><v>1</v></c></row>'), cells)
    assert values(parts) == {(1, k): e for k, e in enumerate(pairs, start=1)}


def test_a_file_with_rich_values_keeps_them_and_numbers_after_them(tmp_path):
    with zipfile.ZipFile(FILES / "excel" / "handmade.xlsx") as z:
        before = {n: z.read(n) for n in z.namelist()}
        sheet = next(n for n in z.namelist() if n.startswith("xl/worksheets/sheet"))
    src = tmp_path / "in.xlsx"
    src.write_bytes((FILES / "excel" / "handmade.xlsx").read_bytes())
    with xlio.open(src) as wb:
        name = wb.sheets[0].name
        vms = {(c.row, c.column): c.vm for c in wb.sheets[0].cells() if c.vm is not None}
    out = tmp_path / "out.xlsx"
    xlio.patch(src, out, cells={name: {(40, 1): xlio.CellEdit(None, E.SPILL)}})
    with zipfile.ZipFile(out) as z:
        after = {n: z.read(n) for n in z.namelist()}
    changed = {n for n in after if after[n] != before.get(n)}
    assert changed == {sheet, "xl/metadata.xml", "xl/richData/rdrichvalue.xml",
                       "xl/richData/rdrichvaluestructure.xml", "xl/workbook.xml"}  # fmt: skip
    for part in changed - {
        sheet,
        "xl/workbook.xml",
    }:  # the old bytes stay, the new ones go at the lists' ends
        old = re.sub(rb'count="\d+"', b"", before[part])
        new = re.sub(rb'count="\d+"', b"", after[part])
        assert all(piece in new for piece in re.split(rb"</[^>]+>", old) if piece), part
    assert b'<s t="_localImage">' in after["xl/richData/rdrichvaluestructure.xml"]
    assert b'<rv s="1"><v>8</v><v>0</v></rv>' in after["xl/richData/rdrichvalue.xml"]
    assert b'<c r="A40" t="e" vm="2"><v>#VALUE!</v></c>' in after[sheet]
    with xlio.open(out) as wb:
        cells = {(c.row, c.column): c for c in wb.sheets[0].cells()}
    assert {at: cells[at].vm for at in vms} == vms
    assert cells[40, 1].value == E.SPILL


def test_an_error_structure_the_file_holds_is_reused(tmp_path):
    pytest.importorskip("openpyxl")
    from capture.errors_probe import cases, control_workbook, fill
    from capture.probe import build

    data = build(control_workbook(fill), next(c for c in cases() if c.name == "rich 13"))
    src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    src.write_bytes(data)
    with xlio.open(src) as wb:
        name = wb.sheets[0].name
    xlio.patch(src, out, cells={name: {(5, 1): xlio.CellEdit(None, E.FIELD)}})
    with zipfile.ZipFile(out) as z:
        assert z.read("xl/richData/rdrichvaluestructure.xml").count(b"<s ") == 1
        assert b'<rv s="0"><v>12</v><v>0</v></rv>' in z.read("xl/richData/rdrichvalue.xml")
    with xlio.open(out) as wb:
        got = {(c.row, c.column): c.value for c in wb.sheets[0].cells()}
    assert (got[1, 1], got[5, 1]) == (E.CALC, E.FIELD)


def test_a_dynamic_array_and_a_rich_error_share_one_metadata_part(tmp_path):
    cells = {(1, 2): xlio.CellEdit("SEQUENCE(2)", E.SPILL, "B1:B1", dynamic=True)}
    parts = written(tmp_path, package('<row r="1"><c r="A1"><v>1</v></c></row>'), cells)
    meta = parts["xl/metadata.xml"]
    assert re.findall(rb'metadataType name="(\w+)"', meta) == [b"XLDAPR", b"XLRICHVALUE"]
    assert b'<cellMetadata count="1"><bk><rc t="1" v="0"/></bk></cellMetadata>' in meta
    assert b'<valueMetadata count="1"><bk><rc t="2" v="0"/></bk></valueMetadata>' in meta
    assert meta.index(b"<cellMetadata") < meta.index(b"<valueMetadata")
    assert re.search(rb'<c r="B1" cm="1" t="e" vm="1">', parts["xl/worksheets/sheet1.xml"])
    assert values(parts)[1, 2] == E.SPILL


# recalculate=: formula cells marked for Excel to recalculate, as Excel marks a blocked dynamic
# array's anchor (ca="1" aca="1") and a cell depending on it (ca="1") in the copy it saves, on
# both platforms (xlrecalc's clock_marks capture, cells C1 and E1:
# https://github.com/sheetmill/xlrecalc/blob/fc91e48/tests/captures/clock_marks.tsv and
# https://github.com/sheetmill/xlrecalc/blob/fc91e48/tests/captures/windows/clock_marks.tsv).
ROWS = (
    '<row r="1"><c r="A1" t="e"><f t="array" ref="A1:A1">_xlfn.SEQUENCE(2)</f><v>#VALUE!</v></c>'
    '<c r="B1"><f>A1</f><v>0</v></c><c r="C1"><f ca="1">A1</f><v>0</v></c>'
    '<c r="D1"><f t="shared" ref="D1:D2" si="0">C1</f><v>0</v></c><c r="E1"><v>5</v></c></row>'
    '<row r="2"><c r="A2"><v>3</v></c><c r="D2"><f t="shared" si="0"/><v>0</v></c></row>'
)


def test_listed_formula_cells_are_marked_and_others_keep_theirs(tmp_path):
    src, out = tmp_path / "in.xlsx", tmp_path / "out.xlsx"
    src.write_bytes(package(ROWS))
    marks = {(1, 1), (1, 2), (1, 5), (2, 4)}
    n = xlio.patch(src, out, cached={"Data": lambda r, c: E.SPILL if (r, c) == (1, 1) else None},
                   recalculate={"Data": marks}, full_calc_on_load=False)  # fmt: skip
    with zipfile.ZipFile(out) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    assert '<c r="A1" t="e" vm="1"><f t="array" ref="A1:A1" aca="1" ca="1">' in sheet
    assert '<c r="B1"><f ca="1">A1</f><v>0</v></c>' in sheet
    assert '<c r="C1"><f ca="1">A1</f>' in sheet  # not listed: its mark kept
    assert '<c r="D2"><f t="shared" si="0" ca="1"/>' in sheet
    assert '<c r="E1"><v>5</v></c>' in sheet  # listed, but no formula
    assert n == 3
    again = tmp_path / "again.xlsx"
    assert xlio.patch(out, again, recalculate={"Data": marks}, full_calc_on_load=False) == 0


def test_an_edited_dynamic_anchor_is_marked(tmp_path):
    cells = {(1, 2): xlio.CellEdit("_xlfn.SEQUENCE(2)", E.SPILL, "B1:B1", dynamic=True),
             (1, 3): xlio.CellEdit("B1", E.SPILL)}  # fmt: skip
    parts = written(tmp_path, package(ROWS), cells, recalculate={"Data": {(1, 2), (1, 3)}})
    sheet = parts["xl/worksheets/sheet1.xml"].decode()
    assert re.search(r'<c r="B1" cm="1" t="e" vm="1"><f t="array" ref="B1:B1" aca="1" ca="1">',
                     sheet)  # fmt: skip
    assert '<c r="C1" t="e" vm="1"><f ca="1">B1</f>' in sheet
