"""``refresh_pivot`` on pivot tables with formats of their own (``<formats>``), against Excel's.

``tests/files/pivot_formats``: a pivot table Excel for Windows built (``base.xlsx``: Region and
Product on the rows, Year on the columns, Sum of Amount, at ``Pivot!A3``), workbooks in which Excel
formatted part of a pivot table (through its object model or by keys), and templates: format
records written into ``base.xlsx`` (:func:`_template`), some of them on the table laid out with
Region's subtotals at the bottom or in tabular form. Each was refreshed by Excel for Windows and by
Excel for Mac after its source changed (North gone, South added); ``refreshed.tsv`` records the
cells whose value or format then differ from the same layout's unformatted refresh
(``<layout>.refreshed.xlsx``), the same on both platforms. xlio refreshes each input from what
Excel's refresh gives and must write every cell of sheet ``Pivot`` as Excel did, and keep the
records as they are.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path
from typing import Any

import pytest

import xlio
import xlio.edit

FILES = Path(__file__).parent / "files" / "pivot_formats"

# The templates' parts ------------------------------------------------------------------------

_FILL = '<dxf><fill><patternFill patternType="solid"><bgColor rgb="{}"/></patternFill></fill></dxf>'
_COLORS = {"red": "FFFF0000", "green": "FF00FF00", "blue": "FF0000FF", "yellow": "FFFFFF00"}
_LAB = 'dataOnly="0" labelOnly="1" fieldPosition="0"'
_LAB0 = 'dataOnly="0" labelOnly="1" outline="0" fieldPosition="0"'
_DAT = 'collapsedLevelsAreSubtotals="1" fieldPosition="0"'
_ALL = ('defaultSubtotal="1" sumSubtotal="1" countASubtotal="1" avgSubtotal="1" maxSubtotal="1" '
        'minSubtotal="1" productSubtotal="1" countSubtotal="1" stdDevSubtotal="1" '
        'stdDevPSubtotal="1" varSubtotal="1" varPSubtotal="1"')  # fmt: skip

Ref = tuple[int, list[int] | None, str]
Area = tuple[str, list[Ref]]

# case: (layout, [(dxf, area), ...], extra settings); an area: its attributes and references,
# each (field, x indexes or None, more attributes)
TEMPLATES: dict[str, tuple[str, list[tuple[str, Area]], dict[str, Any]]] = {
    "t_sub_lab": ("compact", [("red", (_LAB, [(0, [2], 'defaultSubtotal="1"')]))], {}),
    "t_allsub_data": ("compact", [("red", ('outline="0" fieldPosition="0"',
                                           [(0, [2], _ALL + ' selected="0"')]))], {}),
    "t_both_field": ("compact", [("red", ('dataOnly="0" outline="0" fieldPosition="0"',
                                          [(1, None, _ALL)]))], {}),
    "t_all_type": ("compact", [("red", ('type="all" dataOnly="0" outline="0" fieldPosition="0"',
                                        []))], {}),
    "t_all_data": ("compact", [("red", ('type="all" outline="0" fieldPosition="0"', []))], {}),
    "t_grandrow_both": ("compact", [("red", ('dataOnly="0" grandRow="1" outline="0" '
                                             'fieldPosition="0"', []))], {}),
    "t_order_a": ("compact", [("green", (_LAB, [(0, [0], "")])),
                              ("red", (_LAB, [(0, None, "")]))], {}),
    "t_order_b": ("compact", [("red", (_LAB, [(0, None, "")])),
                              ("green", (_LAB, [(0, [0], "")]))], {}),
    "t_merge": ("compact", [("yellow", ('outline="0" ' + _DAT, [])),
                            ("bold", (_DAT, [(0, [2], "")]))], {}),
    "t_numfmt": ("compact", [("red", ('outline="0" ' + _DAT, []))], {"data_numfmt": 3}),
    "t_numfmt2": ("compact", [("fmt:0.0", ('outline="0" ' + _DAT, []))], {"data_numfmt": 3}),
    "t_own": ("compact", [("red", (_LAB, [(0, [0], "")]))],
              {"own": {"A6": "italic", "B6": "fill"}}),
    "t_outline0": ("compact", [("red", (_LAB0, [(0, [0], "")]))], {}),
    "t_offset": ("compact", [("red", ('offset="B1" ' + _DAT, [(0, [2], "")]))], {}),
    "t_grandcol_lab": ("compact", [("red", ('dataOnly="0" labelOnly="1" grandCol="1" outline="0" '
                                            'fieldPosition="0"', []))], {}),
    "t_topright": ("compact", [("red", ('type="topRight" dataOnly="0" labelOnly="1" outline="0" '
                                        'fieldPosition="0"', []))], {}),
    "t_colbtn": ("compact", [("red", ('field="2" type="button" dataOnly="0" labelOnly="1" '
                                      'outline="0" axis="axisCol" fieldPosition="0"', []))], {}),
    "t_sel_swap": ("compact", [("red", (_LAB, [(0, [2], ""), (1, [1], 'selected="0"')]))], {}),
    "t_col_data": ("compact", [("red", (_DAT, [(2, [0], "")]))], {}),
    "t_prod_data": ("compact", [("red", (_DAT, [(1, [1], "")]))], {}),
    "h_bot_sub_lab": ("bottom", [("red", (_LAB, [(0, [2], 'defaultSubtotal="1"')]))], {}),
    "h_bot_allsub": ("bottom", [("red", ('outline="0" fieldPosition="0"',
                                         [(0, [2], _ALL + ' selected="0"')]))], {}),
    "h_bot_allsub_both": ("bottom", [("red", ('dataOnly="0" outline="0" fieldPosition="0"',
                                              [(0, None, _ALL)]))], {}),
    "h_bot_item_data": ("bottom", [("red", (_DAT, [(0, [2], "")]))], {}),
    "h_bot_outline0_data": ("bottom", [("red", ('outline="0" ' + _DAT, [(0, [2], "")]))], {}),
    "h_bot_outline0_lab": ("bottom", [("red", (_LAB0, [(0, [0], "")]))], {}),
    "h_cmp_outline0_data": ("compact", [("red", ('outline="0" ' + _DAT, [(0, [2], "")]))], {}),
    "h_tab_lab": ("tabular", [("red", (_LAB, [(0, [2], "")]))], {}),
    "h_tab_child": ("tabular", [("red", (_LAB, [(0, [2], 'selected="0"'), (1, [1], "")]))], {}),
    "h_tab_sel_swap": ("tabular", [("red", (_LAB, [(0, [2], ""), (1, [1], 'selected="0"')]))], {}),
    "h_tab_outline0": ("tabular", [("red", (_LAB0, [(0, [2], "")]))], {}),
    "h_tab_sub_lab": ("tabular", [("red", (_LAB, [(0, [2], 'defaultSubtotal="1"')]))], {}),
    "h_tab_allsub": ("tabular", [("red", ('outline="0" fieldPosition="0"',
                                          [(0, [2], _ALL + ' selected="0"')]))], {}),
    "h_tab_whole": ("tabular", [("red", ('type="all" dataOnly="0" outline="0" fieldPosition="0"',
                                         []))], {}),
    "h_tab_origin": ("tabular", [("red", ('type="origin" dataOnly="0" labelOnly="1" outline="0" '
                                          'fieldPosition="0"', []))], {}),
    "r_bot_lab": ("bottom", [("red", (_LAB, [(0, [2], "")]))], {}),
    "r_bot_child_data": ("bottom", [("red", (_DAT, [(0, [2], 'selected="0"'), (1, [1], "")]))], {}),
    "r_bot_col_data": ("bottom", [("red", (_DAT, [(2, [1], "")]))], {}),
    "r_tab_lab_o0": ("tabular", [("red", (_LAB0, [(0, [0], "")]))], {}),
    "r_tab_prod_all": ("tabular", [("red", (_LAB, [(1, None, "")]))], {}),
    "r_tab_item_data": ("tabular", [("red", (_DAT, [(0, [2], "")]))], {}),
    "r_tab_off_iv1": ("tabular", [("red", ('offset="IV1" ' + _LAB, [(0, [2], "")]))], {}),
    "r_tab_off_a2": ("tabular", [("red", ('offset="A2" ' + _LAB, [(0, [2], "")]))], {}),
    "r_tab_grand_lab": ("tabular", [("red", ('dataOnly="0" labelOnly="1" grandRow="1" '
                                             'outline="0" fieldPosition="0"', []))], {}),
    "r_cmp_o0_off_a2": ("compact", [("red", ('offset="A2" ' + _LAB0, [(0, [0], "")]))], {}),
}  # fmt: skip

# Workbooks Excel formatted, by layout (each input is <case>.xlsx)
FORMATTED = {
    "compact": ["col_item", "data_hdr", "grand_col", "grand_row", "keys_bold", "keys_val",
                "lab_child", "lab_east", "lab_item", "numfmt", "overlap", "row_full", "row_hdr",
                "sub_vals", "val_cell", "values", "west_block", "whole"],
    "bottom": ["o_bot_item", "o_bot_total"],
    "tabular": ["o_tab_region", "o_tab_total"],
    "two_values": ["b2_cell", "b2_col", "b2_hdr", "b2_row", "two_values"],
    "three_rows": ["c3_prod_val", "c3_year", "c3_year_line", "three_rows"],
}  # fmt: skip


def _dxf(spec: str) -> str:
    if spec in _COLORS:
        return _FILL.format(_COLORS[spec])
    if spec == "bold":
        return "<dxf><font><b/></font></dxf>"
    return f'<dxf><numFmt numFmtId="170" formatCode="{spec[4:]}"/></dxf>'


def _area(spec: Area) -> str:
    attrs, refs = spec
    if not refs:
        return f"<pivotArea {attrs}/>"
    body = "".join(
        f'<reference field="{f}"{" " + more if more else ""}>'
        + "".join(f'<x v="{v}"/>' for v in xs or [])
        + "</reference>"
        for f, xs, more in refs
    )
    return f'<pivotArea {attrs}><references count="{len(refs)}">{body}</references></pivotArea>'


def _template(
    layout: str, formats: list[tuple[str, Area]], extra: dict[str, Any], miss0: bool = False
) -> bytes:
    """``base.xlsx`` with ``formats`` written into its pivot table, laid out as ``layout``."""
    out = io.BytesIO()
    with zipfile.ZipFile(FILES / "base.xlsx") as src, zipfile.ZipFile(out, "w") as dst:
        styles = src.read("xl/styles.xml").decode()
        for info in src.infolist():
            data = src.read(info)
            text = data.decode() if info.filename.endswith(".xml") else ""
            if info.filename == "xl/styles.xml":
                dxfs = "".join(_dxf(d) for d, _ in formats)
                text = text.replace(
                    '<dxfs count="0"/>', f'<dxfs count="{len(formats)}">{dxfs}</dxfs>'
                )
                if extra.get("own"):  # an italic font and a fill of the cells' own
                    text = re.sub(r'<fonts count="1"([^>]*)>(.*?)</fonts>', lambda m: (
                        f'<fonts count="2"{m[1]}>{m[2]}<font><i/><sz val="11"/><color theme="1"/>'
                        '<name val="Calibri"/><family val="2"/><scheme val="minor"/></font>'
                        "</fonts>"),
                        text, flags=re.S)  # fmt: skip
                    text = re.sub(r'<fills count="2">(.*?)</fills>', lambda m: (
                        f'<fills count="3">{m[1]}<fill><patternFill patternType="solid"><fgColor '
                        'rgb="FF00B0F0"/><bgColor indexed="64"/></patternFill></fill></fills>'),
                        text, flags=re.S)  # fmt: skip
                    n = int(re.search(r'<cellXfs count="(\d+)">', text)[1])  # type: ignore[index]
                    text = text.replace(f'<cellXfs count="{n}">', f'<cellXfs count="{n + 2}">')
                    text = text.replace("</cellXfs>", (
                        '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" '
                        'applyFont="1"/>'
                        '<xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" '
                        'applyFill="1"/>'
                        "</cellXfs>"))  # fmt: skip
            elif info.filename == "xl/pivotTables/pivotTable1.xml":
                if formats:
                    body = "".join(f'<format dxfId="{i}">{_area(a)}</format>'
                                   for i, (_, a) in enumerate(formats))  # fmt: skip
                    text = text.replace(
                        "</dataFields>",
                        f'</dataFields><formats count="{len(formats)}">{body}</formats>',
                    )
                row = '<pivotField axis="axisRow" showAll="0">'
                if layout == "bottom":  # Region's subtotals at the bottom of its groups
                    text = text.replace(
                        row, '<pivotField axis="axisRow" showAll="0" subtotalTop="0">', 1
                    )
                elif layout == "tabular":  # each field neither compact nor in outline form
                    text = text.replace(
                        row, '<pivotField axis="axisRow" compact="0" outline="0" showAll="0">'
                    )
                    text = text.replace('<pivotField axis="axisCol" showAll="0">',
                                        '<pivotField axis="axisCol" compact="0" outline="0" '
                                        'showAll="0">')  # fmt: skip
                elif layout == "outline":  # each row field in outline form
                    text = text.replace(row, '<pivotField axis="axisRow" compact="0" showAll="0">')
                if "data_numfmt" in extra:
                    text = re.sub(r'(<dataField [^>]*baseItem="0")',
                                  rf'\1 numFmtId="{extra["data_numfmt"]}"', text)  # fmt: skip
            elif info.filename == "xl/worksheets/sheet3.xml" and extra.get("own"):
                n = int(re.search(r'<cellXfs count="(\d+)"', styles)[1])  # type: ignore[index]
                for cell, which in extra["own"].items():
                    s = n + {"italic": 0, "fill": 1}[which]
                    text = re.sub(rf'<c r="{cell}"( s="\d+")?', f'<c r="{cell}" s="{s}"', text)
            elif info.filename == "xl/pivotCache/pivotCacheDefinition1.xml" and miss0:
                text = text.replace("<pivotCacheDefinition ",
                                    '<pivotCacheDefinition missingItemsLimit="0" ', 1)  # fmt: skip
            dst.writestr(info, text.encode() if text else data)
    return out.getvalue()


# Comparing -----------------------------------------------------------------------------------


def _list(styles: str, name: str, tag: str) -> list[str]:
    m = re.search(rf"<{name}\b[^>]*?(?:/>|>(.*?)</{name}>)", styles, re.S)
    body = (m[1] or "") if m else ""
    return re.findall(rf"<{tag}\b[^>]*?/>|<{tag}\b[^>]*?>.*?</{tag}>", body, re.S)


def _cells(data: bytes) -> dict[str, tuple[str, ...]]:
    """Sheet Pivot's cells: each value and its format (number format, font, fill, alignment,
    flags), as ``refreshed.tsv`` records them."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        styles = z.read("xl/styles.xml").decode()
    xfs = _list(styles, "cellXfs", "xf")
    fonts, fills = _list(styles, "fonts", "font"), _list(styles, "fills", "fill")
    codes = dict(re.findall(r'<numFmt numFmtId="(\d+)" formatCode="([^"]*)"', styles))
    out = {}
    for c in xlio.open(io.BytesIO(data))["Pivot"].cells():
        xf = xfs[c.style]
        a = dict(re.findall(r'(\w+)="([^"]*)"', xf.split(">")[0]))
        align = re.search(r"<alignment[^>]*/>", xf)
        number = a.get("numFmtId", "0")
        flags = " ".join(sorted(k for k in a if k.startswith("apply") or k == "pivotButton"))
        out[f"{c.column},{c.row}"] = (repr(c.value), codes.get(number, number),
                                      fonts[int(a.get("fontId", 0))],
                                      fills[int(a.get("fillId", 0))],
                                      align[0] if align else "", flags)  # fmt: skip
    return out


def _excel() -> dict[str, dict[str, tuple[str, ...] | None]]:
    rows: dict[str, dict[str, tuple[str, ...] | None]] = {}
    for line in (FILES / "refreshed.tsv").read_text(encoding="utf-8").splitlines():
        if line.startswith(("#", "case\t")):
            continue
        case, platform, cell, value, *form = line.split("\t")
        assert platform == "both"
        rows.setdefault(case, {})[cell] = None if form == ["absent"] else (value, *form)
    return rows


EXCEL = _excel()
CASES = {c: (layout, None) for layout, cs in FORMATTED.items() for c in cs} | {
    c: (layout, (formats, extra)) for c, (layout, formats, extra) in TEMPLATES.items()
}


def _input(case: str) -> bytes:
    layout, made = CASES[case]
    if made is None:
        return (FILES / f"{case}.xlsx").read_bytes()
    return _template(layout, *made)


def _refreshed(layout: str) -> Any:
    """What Excel's refresh of a table of ``layout`` gives, as ``refresh_pivot`` takes it."""
    from tests.test_pivot_refresh import _refresh_of

    book = xlio.open(FILES / f"{layout}.refreshed.xlsx")
    (table,) = book["Pivot"].pivot_tables
    cells = {(c.row, c.column): c.value for c in book["Pivot"].cells()}
    return _refresh_of(table, list(table.cache.records()), cells)


def _ours(data: bytes, layout: str, platform: str) -> bytes:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data), platform=platform) as package:
        package.sheet("Pivot").refresh_pivot("PT", _refreshed(layout))
        package.save_to(out)
    return out.getvalue()


def _formats(data: bytes) -> bytes:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        part = z.read("xl/pivotTables/pivotTable1.xml")
    found = re.search(rb"<formats\b.*?</formats>", part, re.S)
    return found[0] if found else b""


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", sorted(CASES))
def test_a_refresh_formats_the_cells_as_excel_does(case, platform):
    layout = CASES[case][0]
    data = _input(case)
    ours = _ours(data, layout, platform)
    expected: dict[str, tuple[str, ...] | None] = {
        **_cells((FILES / f"{layout}.refreshed.xlsx").read_bytes()),
        **EXCEL.get(case, {}),
    }
    assert _cells(ours) == {k: v for k, v in expected.items() if v is not None}
    assert _formats(ours) == _formats(data)  # the records kept as they are


def test_every_case_excel_formatted_differently_is_here():
    assert set(EXCEL) <= set(CASES)


@pytest.mark.parametrize(
    ("made", "message"),
    [
        (("outline", [("red", (_LAB, [(0, [2], "")]))], {}), "neither in compact"),
        (("compact", [("red", (_LAB, [(0, [3], "")]))], {}), "not a data item"),
        (("compact", [("red", ('type="data" fieldPosition="0"', []))], {}), "of type data"),
        (("compact", [("red", ('outline="0" ' + _DAT, [(0, [2], _ALL), (1, [1], _ALL)]))], {}),
         "two references flagged"),
        (("compact", [("red", ('field="0" type="button" dataOnly="0" labelOnly="1" '
                               'axis="axisPage" fieldPosition="0"', []))], {}), "axisPage"),
        (("compact", [("red", ('dataOnly="0" labelOnly="1" fieldPosition="0"',
                               [(0, [2], ""), (4294967294, [0], 'selected="0"')]))], {}),
         "more than one axis"),
    ],
)  # fmt: skip
def test_shapes_not_captured_are_refused_by_name(made, message):
    data = _template(*made)
    with pytest.raises(ValueError, match=message):
        _ours(data, "compact", "windows")


def test_missing_items_dropped_are_refused():
    data = _template("compact", [("red", (_LAB, [(0, [2], "")]))], {}, miss0=True)
    with pytest.raises(ValueError, match="drops missing items"):
        _ours(data, "compact", "windows")


def test_a_differential_border_is_refused():
    data = _template("compact", [("red", ('outline="0" ' + _DAT, []))], {})
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename == "xl/styles.xml":
                border = b'<dxf><border><left style="thin"/></border></dxf>'
                body = re.sub(rb"<dxf>.*?</dxf>", border, body, count=1)
            dst.writestr(info, body)
    with pytest.raises(ValueError, match="setting border"):
        _ours(out.getvalue(), "compact", "windows")
