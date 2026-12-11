"""Merges over the cells of a shared formula, and the most cells a pivot table is laid out with."""

from __future__ import annotations

import io
import zipfile

import pytest

import xlio
import xlio.edit
from tests.test_pivot_refresh import _refresh
from xlio import _pivot_write

pytest.importorskip("xlsxwriter")


def _workbook() -> bytes:
    """B2:B4 share ``A2*2``, its text in B2; A1:A4 are numbers."""
    import xlsxwriter

    made, out = io.BytesIO(), io.BytesIO()
    book = xlsxwriter.Workbook(made, {"in_memory": True})
    sheet = book.add_worksheet("S")
    sheet.write_column("A1", [1, 2, 3, 4])
    for row in (2, 3, 4):
        sheet.write_formula(f"B{row}", f"=A{row}*2", None, row * 2)
    book.close()
    with zipfile.ZipFile(made) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename == "xl/worksheets/sheet1.xml":
                body = body.replace(b"<f>A2*2</f>", b'<f t="shared" ref="B2:B4" si="0">A2*2</f>')
                for text in (b"<f>A3*2</f>", b"<f>A4*2</f>"):
                    assert text in body
                    body = body.replace(text, b'<f t="shared" si="0"/>')
            dst.writestr(info, body)
    return out.getvalue()


def _merged(*box: int) -> dict[tuple[int, int], object]:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(_workbook())) as package:
        package.sheet("S").merge(*box)
        package.save_to(out)
    with xlio.open(out) as book:
        assert len(book["S"].merges) == 1
        return {(c.row, c.column): c.formula for c in book["S"].cells() if c.formula is not None}


def test_a_merge_that_keeps_the_first_cell_or_empties_them_all():
    assert _merged(2, 2, 3, 2).keys() == {(2, 2), (4, 2)}  # B3 alone is emptied
    assert _merged(2, 2, 4, 3).keys() == {(2, 2)}
    assert _merged(1, 1, 4, 2) == {}  # the whole group, under A1
    assert _merged(3, 2, 4, 2).keys() == {(2, 2), (3, 2)}


def test_a_merge_that_would_leave_a_cell_without_its_text():
    """xlio moves no formula text: the cell that keeps the formula is named."""
    for box in ((1, 2, 2, 2), (1, 1, 2, 2), (1, 1, 3, 2)):
        with pytest.raises(ValueError, match=r"empties B2\b.*B[34] keeps"):
            _merged(*box)


def test_a_pivot_table_of_too_many_cells_is_refused_before_it_is_laid_out(monkeypatch):
    from capture import pivot_options

    base = pivot_options.FILES / "r1.xlsx"
    refresh = _refresh(base)
    size = len(refresh.row_lines) * len(refresh.column_lines)
    for most in (size, size - 1):
        monkeypatch.setattr(_pivot_write, "_MOST_VALUES", most)
        out = io.BytesIO()
        with xlio.edit.open(base) as package:
            sheet = package.sheet("Pivot")
            if most == size:
                sheet.refresh_pivot("PT", refresh)
                continue
            with pytest.raises(ValueError, match=f"a pivot table of {size} values"):
                sheet.refresh_pivot("PT", refresh)
            assert not sheet._cells
            package.save_to(out)
