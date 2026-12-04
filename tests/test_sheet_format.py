"""A sheet's default column width, as Excel writes it (capture ``sheet_format``).

Each case sets a sheet's standard width (Format > Default Width) on a base Excel saved and saves
it. Excel for Mac (``tests/captures/sheet_format.tsv``) changes only ``defaultColWidth``; the
Windows capture, when present, is matched by ``xlio.edit``'s ``Sheet.set_sheet_format`` record
for record, given the width Excel stored.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it
from capture.layout_apply import COLUMNS, records
from capture.sheet_format import CASES, WINDOWS_CASES, _base_of

import xlio.edit
from xlio.edit import SheetFormat

MAC = Path(__file__).parent / "captures" / "sheet_format.tsv"
WINDOWS = Path(__file__).parent / "captures" / "windows" / "sheet_format.tsv"
STORED = {"width 12.5": 13.28515625, "width 10.7": 11.42578125, "width 0": 0,
          "spans width 12.5": 13.28515625}  # fmt: skip
SHEETS = {"spans width 12.5": "Data"}


def table(path: Path) -> dict[str, dict[tuple[str, str], str]]:
    lines = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    out: dict[str, dict[tuple[str, str], str]] = {}
    for case, kind, index, xml in lines[lines.index(COLUMNS) + 1 :]:
        out.setdefault(case, {})[kind, index] = xml
    return out


def test_the_mac_changes_only_the_default_width():
    mac = table(MAC)
    assert set(mac) == set(CASES)
    for case in STORED:
        base = mac["spans base" if case.startswith("spans") else "base"]
        changed = {k: v for k, v in mac[case].items() if base.get(k) != v}
        assert set(changed) == {("sheetFormatPr", "")}, case
        drop = re.compile(r' defaultColWidth="[^"]*"')
        assert drop.sub("", changed["sheetFormatPr", ""]) == drop.sub("", base["sheetFormatPr", ""])


@pytest.mark.skipif(not WINDOWS.exists(), reason="the Windows capture is not in this tree")
@pytest.mark.parametrize("case", list(STORED))
def test_the_sheet_writes_what_excel_for_windows_writes(case, tmp_path):
    win = table(WINDOWS)
    assert set(win) == set(WINDOWS_CASES)
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(_base_of(case)) as package:
        sheet = package.sheet(SHEETS.get(case, "Sheet1"))
        sheet.set_sheet_format(SheetFormat(default_column_width=STORED[case]))
        package.save(out)
    ours = {(k, i): x for k, i, x in records(out.read_bytes())}
    assert ours == win[case]


def _without_format(tmp_path: Path) -> Path:
    import xlsxwriter

    built, base = tmp_path / "built.xlsx", tmp_path / "base.xlsx"
    wb = xlsxwriter.Workbook(str(built))
    wb.add_worksheet("Sheet1").write_number(0, 0, 1)
    wb.close()
    out = io.BytesIO()
    with zipfile.ZipFile(built) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            data = src.read(info)
            if info.filename == "xl/worksheets/sheet1.xml":
                data = re.sub(rb"<sheetFormatPr\b[^>]*/>", b"", data)
            dst.writestr(info, data)
    base.write_bytes(out.getvalue())
    return base


def test_a_sheet_without_defaults_gains_them_before_its_cells(tmp_path):
    base, out = _without_format(tmp_path), tmp_path / "out.xlsx"
    with xlio.edit.open(base) as package:
        package.sheet("Sheet1").set_sheet_format(
            SheetFormat(default_column_width=13.28515625, default_row_height=15)
        )
        package.save(out)
    with zipfile.ZipFile(out) as z:
        sheet = z.read("xl/worksheets/sheet1.xml")
    assert (
        b'<sheetFormatPr defaultColWidth="13.28515625" defaultRowHeight="15"/><sheetData>' in sheet
    )


def test_a_sheet_without_defaults_needs_a_row_height(tmp_path):
    base = _without_format(tmp_path)
    with xlio.edit.open(base) as package:
        package.sheet("Sheet1").set_sheet_format(SheetFormat(default_column_width=10))
        with pytest.raises(ValueError, match="default_row_height"):
            package.save(tmp_path / "out.xlsx")
