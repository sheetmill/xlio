"""A table style rendered into cell formats, against Excel's Convert to Range on both platforms.

Each case of capture ``table_convert`` is rebuilt (its base, with the table in it), the table's
style laid into its cells through :meth:`xlio.Table.cell_formats` and
``xlio.edit.Styles.table_format``, and every cell's format compared, record by record (font,
fill, border, number format, apply flags), with the one Excel saved. The records' order differs
between the platforms themselves, so the cells' formats are compared, not the indexes.
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")
from capture import table_convert

import xlio
import xlio.edit
from xlio import presets

CAPTURES = Path(__file__).parent / "captures"
_ATTR = re.compile(r'(\w+)="([^"]*)"')
Formats = dict[str, tuple[str, ...]]


def _captured(path: Path, case: str) -> list[tuple[str, str, str]]:
    out = []
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.startswith(("#", "case\t")):
            continue
        name, kind, index, xml = line.split("\t")
        if name == case:
            out.append((kind, index, xml))
    return out


def _resolved(rows: list[tuple[str, str, str]]) -> Formats:
    """Each cell of A1:G9 to its format's records: font, fill, border, number format, flags."""
    lists: dict[str, dict[int, str]] = {}
    cells = {}
    for kind, index, xml in rows:
        if " " in index:
            name, k = index.split(" ")
            lists.setdefault(name, {})[int(k)] = xml
        elif kind == "cell" and xml.isdigit():
            cells[index] = int(xml)
    out = {}
    for ref, s in cells.items():
        attrs = dict(_ATTR.findall(lists["cellXfs"][s]))
        flags = tuple(sorted(f"{k}={v}" for k, v in attrs.items() if k.startswith("apply")))
        out[ref] = (
            lists["fonts"][int(attrs.get("fontId", "0"))],
            lists["fills"][int(attrs.get("fillId", "0"))],
            lists["borders"][int(attrs.get("borderId", "0"))],
            attrs.get("numFmtId", "0"),
            *flags,
        )
    return out


def _rendered(tmp_path: Path, case: str) -> Formats:
    options, extras = table_convert.CASES[case]
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    table_convert._book(base, options, extras)
    with xlio.open(base) as wb:
        sheet = wb["Data"]
        (table,) = sheet.tables
        name = table.style.name if table.style is not None else None
        style = wb.styles.table_style(name) if name else None
        styles_of = {(c.row, c.column): c.style for c in sheet.cells() if c.style}
    with xlio.edit.open(base) as package:
        edit = package.sheet("Data")
        if style is not None:
            for (row, column), dxf in table.cell_formats(style).items():
                s = styles_of.get((row, column), 0)
                edit.set_style(row, column, package.styles.table_format(s, dxf))
        package.save(out)
    data = out.read_bytes()
    return _resolved([tuple(r) for r in table_convert.records(data)])  # type: ignore[misc]


@pytest.mark.parametrize("platform", ["mac", "windows"])
@pytest.mark.parametrize("case", list(table_convert.CASES))
def test_convert_to_range_is_excel_s(tmp_path, case, platform):
    path = CAPTURES / ("table_convert.tsv" if platform == "mac" else "windows/table_convert.tsv")
    excel = _resolved(_captured(path, case))
    assert _rendered(tmp_path, case) == excel


def test_mac_script_route_is_the_ui_s():
    path = CAPTURES / "table_convert.tsv"
    assert _resolved(_captured(path, "medium2 script")) == _resolved(_captured(path, "medium2"))


def _table(ref: str, **options: bool) -> xlio.Table:
    info = xlio.TableStyleInfo("TableStyleMedium2", **options)
    return xlio.Table("T", "T", ref, style=info)


def test_regions_stack_in_ecma_order():
    style = presets.table_style("TableStyleMedium2")
    assert style is not None
    table = _table("B2:D6", show_row_stripes=True, show_first_column=True)
    assert table.style_regions(style) == (
        ("wholeTable", (2, 2, 6, 4)),
        ("firstRowStripe", (3, 2, 3, 4)),
        ("firstRowStripe", (5, 2, 5, 4)),
        ("firstColumn", (2, 2, 6, 2)),
        ("headerRow", (2, 2, 2, 4)),
    )


def test_stripes_skip_hidden_rows_when_asked():
    style = presets.table_style("TableStyleMedium2")
    assert style is not None
    table = _table("B2:D6", show_row_stripes=True)
    stripes = [r for k, r in table.style_regions(style, hidden_rows={4}) if k == "firstRowStripe"]
    assert stripes == [(3, 2, 3, 4), (6, 2, 6, 4)]


def test_no_style_info_no_regions():
    style = presets.table_style("TableStyleMedium2")
    assert style is not None
    assert xlio.Table("T", "T", "A1:B3").style_regions(style) == ()
    assert xlio.Table("T", "T", "A1:B3").cell_formats(style) == {}
