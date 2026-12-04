"""A part xlio makes begins as Excel's own: the XML declaration, then CR LF.

Every XML part of the workbooks Excel saved in ``tests/files/excel/`` begins so: the shared
strings, ``metadata.xml``, the rich-data parts and every relationships part included.
"""

from __future__ import annotations

import zipfile
from pathlib import Path

import pytest

import xlio
import xlio.edit

HEAD = b'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n<'
EXCEL = sorted((Path(__file__).parent / "files" / "excel").glob("*.xls*"))


@pytest.mark.parametrize("path", EXCEL, ids=lambda p: p.name)
def test_excel_begins_its_parts_so(path):
    with zipfile.ZipFile(path) as z:
        for name in z.namelist():
            data = z.read(name)
            if data.startswith(b"<?xml"):
                assert data.startswith(HEAD), name


def test_the_parts_xlio_makes_begin_so(tmp_path):
    xlsxwriter = pytest.importorskip("xlsxwriter")
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    wb = xlsxwriter.Workbook(str(base))  # numbers only: no shared strings, no metadata
    wb.add_worksheet("Sheet1").write_number(0, 0, 1)
    wb.close()
    cells = {
        (2, 1): xlio.CellEdit(None, "text"),
        (3, 1): xlio.CellEdit("SEQUENCE(2)", 1.0, array_ref="A3:A4", dynamic=True),
    }
    xlio.patch(base, out, cells={"Sheet1": cells})
    with xlio.edit.open(out) as package:
        package.add("xl/custom.xml", b"<?xml?><x/>", "application/xml")
        package.relate("xl/worksheets/sheet1.xml", "xl/custom.xml", "urn:example")
        package.save(tmp_path / "final.xlsx")
    with zipfile.ZipFile(tmp_path / "final.xlsx") as z:
        for name in (
            "xl/sharedStrings.xml",
            "xl/metadata.xml",
            "xl/worksheets/_rels/sheet1.xml.rels",
        ):
            assert z.read(name).startswith(HEAD), name
