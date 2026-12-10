"""Lines back to the sheet's defaults and given a format outright (capture ``line_reset``), and
the sheet's outline properties (capture ``outline_group``, case ``above``)."""

from __future__ import annotations

import io
import re
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it

from capture import line_reset, outline_group

import xlio.edit
from xlio._restyle import StyleChange
from xlio.edit import ColumnChange, RowChange

CAPTURES = Path(__file__).parent / "captures"
KEPT = ("width", "customWidth", "style", "hidden", "ht", "customHeight", "s", "customFormat",
        "outlineLevel")  # fmt: skip


def _captured(platform: str, suite: str) -> dict[str, list[list[str]]]:
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    out: dict[str, list[list[str]]] = {}
    for line in (folder / f"{suite}.tsv").read_text(encoding="utf-8").splitlines():
        if line and not line.startswith(("#", "case\t")):
            case, *rest = line.split("\t")
            out.setdefault(case, []).append(rest)
    return out


def _lines(rows: list[list[str]]) -> dict[str, dict[str, str]]:
    out = {}
    for kind, index, xml in rows:
        if kind not in ("col", "row") or xml == "absent":
            continue
        attrs = dict(re.findall(r'(\w+)="([^"]*)"', xml))
        key = f"col {attrs['min']}" if kind == "col" else f"row {index}"
        kept = {k: v for k, v in attrs.items() if k in KEPT}
        if kept:
            out[key] = kept
    return out


@pytest.mark.parametrize("platform", ["mac", "windows"])
@pytest.mark.parametrize("case", list(line_reset.CASES))
def test_lines_cut_away_and_pasted_to(tmp_path, platform, case):
    """xlio's reset and outright format give the lines Excel leaves and writes on a cut."""
    excel = _captured(platform, "line_reset")[case]
    width = float(re.findall(r'width="([^"]*)"', next(r[2] for r in excel if r[0] == "col"))[0])
    base = line_reset.bases(tmp_path)[case]
    with xlio.open(base) as book:
        style = book["Data"].columns[0].style
    out = io.BytesIO()
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        if case == "column":
            sheet.reset_columns(2, 2)
            sheet.set_columns(5, 5, ColumnChange(width=width, style=style))
        else:
            sheet.reset_rows(3, 3)
            sheet.set_rows(3, 3, RowChange(outline_level=0))  # joins the reset
            sheet.set_rows(8, 8, RowChange(height=30, style=style, outline_level=1))
        package.save_to(out)
    kind = "col" if case == "column" else "row"  # the lines the case moves
    ours = {
        k: v for k, v in _lines(line_reset.records(out.getvalue())).items() if k.startswith(kind)
    }
    assert ours == {k: v for k, v in _lines(excel).items() if k.startswith(kind)}


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_outline_properties_as_excel_writes_them(tmp_path, platform):
    excel = {r[1]: r[2] for r in _captured(platform, "outline_group")["above"]}
    base = outline_group.bases(tmp_path)["rows"]  # summary rows below, by default
    out = io.BytesIO()
    with xlio.edit.open(base) as package:
        package.sheet("Data").set_outline_properties(summary_below=False)
        package.save_to(out)
    ours = {r[1]: r[2] for r in outline_group.records(out.getvalue())}
    assert ours["sheetPr"] == excel["sheetPr"]


def test_style_is_not_given_with_format():
    with pytest.raises(ValueError, match="style"):
        ColumnChange(style=1, format=StyleChange(number_format="0.00"))


def _sheet_xml(data: bytes) -> bytes:
    import zipfile

    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return z.read("xl/worksheets/sheet1.xml")


def _book_with_rows() -> bytes:
    openpyxl = pytest.importorskip("openpyxl")
    wb = openpyxl.Workbook()
    ws = wb.active
    for r in range(1, 6):
        ws.cell(r, 1, f"a{r}")
    ws.row_dimensions[3].height = 30
    ws.row_dimensions[9].height = 40  # a row of no cells, kept for its height
    out = io.BytesIO()
    wb.save(out)
    return out.getvalue()


def test_a_row_reset_to_nothing_goes():
    """A row left with no cells and no attribute that counts is dropped, as Excel drops it."""
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(_book_with_rows())) as package:
        package.sheet("Sheet").reset_rows(9, 9)
        package.save_to(out)
    assert b'<row r="9"' not in _sheet_xml(out.getvalue())


def test_a_change_after_a_reset_of_the_same_rows_is_kept():
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(_book_with_rows())) as package:
        sheet = package.sheet("Sheet")
        sheet.reset_rows(3, 3)
        sheet.set_rows(3, 3, RowChange(height=12, hidden=True))
        package.save_to(out)
    row = re.search(rb'<row r="3"[^>]*>', _sheet_xml(out.getvalue()))
    assert row is not None
    for attr in (b'ht="12"', b'hidden="1"', b'customHeight="1"'):
        assert attr in row[0]


def test_outline_properties_back_to_the_defaults_drop_an_emptied_sheet_pr(tmp_path):
    base = outline_group.bases(tmp_path)["rows"]
    first, second = io.BytesIO(), io.BytesIO()
    with xlio.edit.open(base) as package:
        package.sheet("Data").set_outline_properties(summary_below=False)
        package.save_to(first)
    with xlio.edit.open(io.BytesIO(first.getvalue())) as package:
        package.sheet("Data").set_outline_properties(summary_below=True)
        package.save_to(second)
    assert b"sheetPr" not in _sheet_xml(second.getvalue())


def _thick_rows(rows: list[list[str]]) -> dict[str, str]:
    """Rows 1 to 10 without their descent, and ``sheetFormatPr``'s thick flags."""
    out = {}
    for kind, index, xml in rows:
        if kind == "row":
            out[index] = re.sub(r'\s+x14ac:dyDescent="[^"]*"', "", xml)
        elif index == "sheetFormatPr":
            out[index] = " ".join(re.findall(r'thick\w+="1"', xml))
    return out


@pytest.mark.parametrize("platform", ["mac", "windows"])
@pytest.mark.parametrize("case", ["row", "column", "row_undone"])
def test_rows_and_sheets_marked_thick(tmp_path, platform, case):
    """``thick_top``/``thick_bottom`` written where Excel writes them (capture ``line_thick``)."""
    from capture import line_thick

    from xlio.edit import SheetFormat

    excel = _captured(platform, "line_thick")[case]
    expected = _thick_rows(excel)
    heading = float(re.findall(r'ht="([^"]*)"', expected["3" if case == "row" else "1"])[0]) if (
        case != "row_undone") else 0.0  # fmt: skip
    base = line_thick.bases(tmp_path)[case]
    out = io.BytesIO()
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        if case in ("row", "row_undone"):
            sheet.set_rows(3, 3, RowChange(style=1, height=heading or 20.25, custom_height=False,
                                           thick_bottom=True))  # fmt: skip
            sheet.set_rows(4, 4, RowChange(thick_top=True))
        else:
            sheet.set_rows(1, 1, RowChange(height=heading, custom_height=False, thick_bottom=True))
            sheet.set_rows(2, 10, RowChange(thick_top=True, thick_bottom=True))
            sheet.set_sheet_format(SheetFormat(thick_top=True, thick_bottom=True))
        package.save_to(out)
    data = out.getvalue()
    if case == "row_undone":  # then Normal: the flags go, with the style and fitted height
        again = io.BytesIO()
        with xlio.edit.open(io.BytesIO(data)) as package:
            sheet = package.sheet("Data")
            sheet.reset_rows(3, 3)
            sheet.set_rows(3, 3, RowChange(thick_bottom=False))
            sheet.set_rows(4, 4, RowChange(thick_top=False))
            package.save_to(again)
        data = again.getvalue()
    assert _thick_rows(line_thick.records(data)) == expected
