"""Conditional formats added through ``xlio.edit.Sheet.add_conditional_format``.

Capture ``add_parts`` (both platforms) holds what Excel saved for eight rules, one of each kind
(cell value, formula, color scale, data bar with its Excel 2010 twin, icon set, top N, text,
duplicates): the ``conditionalFormatting`` elements, the sheet's extension and the workbook's
``dxfs``. The rules read from those records and added to a plain sheet in turn are written as
Excel saved them, but for the random ids that join a data bar to its twin. Capture ``add_ops``
(Windows) holds where Excel puts the rules it adds through its object model: two in turn, on two
ranges and on one; ``tests/captures/windows/cf_ui.tsv`` holds where Excel's New Rule dialog puts
one (the default route): priority 1, after the sheet's formats in place.
"""

from __future__ import annotations

import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")
from capture import note_anchor

import xlio
import xlio.edit
from xlio import ns
from xlio._conditional import Cfvo, ColorScale, Extension, Rule, read_conditional_formats
from xlio._styles import read_differential_formats

CAPTURES = Path(__file__).parent / "captures"
PLATFORMS = [CAPTURES / "add_parts.tsv", CAPTURES / "windows" / "add_parts.tsv"]
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
GUID = re.compile(r"\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}")


def _records(path: Path) -> dict[tuple[str, str], str]:
    rows = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    return {(r[1], r[2]): r[3] for r in rows if len(r) > 3 and r[0] == "formats saved"}


def _element(text: str) -> ET.Element:
    return ET.fromstring(f'<w xmlns="{MAIN}">{text}</w>')[0]


def _saved(path: Path) -> tuple[str, str, str, list[tuple[str, Rule]]]:
    """Excel's elements, its extension and dxfs, and the rules they hold, in file order."""
    records = _records(path)
    blocks = [records["sheet", f"conditionalFormatting {k}"] for k in range(8)]
    ext_list = records["sheet", "extLst 1"]
    dxfs = records["styles", "dxfs"]
    ext = _element(ext_list)[0]
    formats = read_conditional_formats(
        [_element(b) for b in blocks],
        [Extension(ext.get("uri", ""), ext)],
        read_differential_formats(_element(dxfs)),
    )
    rules = [(f.sqref, rule) for f in formats for rule in f.rules]
    return "".join(blocks), ext_list, dxfs, rules


def _areas(sqref: str) -> list[tuple[int, int, int, int]]:
    from xlio._clear import parse_box

    boxes = [parse_box(r) for r in sqref.split()]
    assert all(b is not None for b in boxes)
    return [b for b in boxes if b is not None]


def _written(tmp_path: Path, rules: list[tuple[str, Rule]]) -> tuple[str, str]:
    base, out = tmp_path / "plain.xlsx", tmp_path / "out.xlsx"
    note_anchor._plain(base)
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        for sqref, rule in rules:
            sheet.add_conditional_format(_areas(sqref), rule, position="last")
        package.save(out)
    with zipfile.ZipFile(out) as z:
        return z.read("xl/worksheets/sheet1.xml").decode(), z.read("xl/styles.xml").decode()


def _ids(text: str) -> str:
    return GUID.sub("{id}", text)


@pytest.mark.parametrize("path", PLATFORMS, ids=["mac", "windows"])
def test_eight_rules_are_written_as_excel_saved_them(tmp_path, path):
    blocks, ext_list, dxfs, rules = _saved(path)
    assert len(rules) == 8
    sheet, styles = _written(tmp_path, rules)
    written = "".join(re.findall(r"<conditionalFormatting\b.*?</conditionalFormatting>", sheet))
    assert _ids(written) == _ids(blocks)
    sheet_ext = re.search(r"<extLst><ext uri=\"\{78C0D931.*</extLst>", sheet)
    assert sheet_ext is not None
    assert _ids(sheet_ext[0]) == _ids(ext_list)
    written_dxfs = re.search(r"<dxfs\b.*?</dxfs>", styles)
    assert written_dxfs is not None
    assert written_dxfs[0] == dxfs
    twin = re.search(r"<x14:id>(\{[^}]*\})</x14:id>", sheet)
    assert twin is not None
    assert f'id="{twin[1]}"' in sheet


def test_the_rules_read_back_as_written(tmp_path):
    _, _, _, rules = _saved(PLATFORMS[0])
    base, out = tmp_path / "plain.xlsx", tmp_path / "out.xlsx"
    note_anchor._plain(base)
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        for sqref, rule in rules:
            sheet.add_conditional_format(_areas(sqref), rule, position="last")
        package.save(out)
    with xlio.open(out) as wb:
        read = [(f.sqref, r) for f in wb["Data"].conditional_formats for r in f.rules]

    def key(rule: Rule) -> tuple[object, ...]:
        return (rule.type, rule.priority, rule.formulas, rule.dxf, rule.operator, rule.text,
                rule.rank, rule.color_scale, rule.data_bar, rule.icon_set,
                rule.x14.data_bar if rule.x14 else None)  # fmt: skip

    assert [(s, key(r)) for s, r in read] == [(s, key(r)) for s, r in rules]


OPS = CAPTURES / "windows" / "add_ops.tsv"
RED = xlio.DifferentialFormat(
    font=xlio.Font(color=xlio.Color(rgb="FF9C0006")),
    fill=xlio.PatternFill(background=xlio.Color(rgb="FFFFC7CE")),
)


def _ops(case: str) -> tuple[str, str]:
    rows = [line.split("\t") for line in OPS.read_text(encoding="utf-8").splitlines()]
    found = {(r[1], r[2]): r[3] for r in rows if len(r) > 3 and r[0] == case}
    blocks = "".join(v for (kind, index), v in sorted(found.items())
                     if kind == "sheet" and index.startswith("conditionalFormatting")
                     and v != "absent")  # fmt: skip
    return blocks, found["styles", "dxfs"]


@pytest.mark.parametrize(
    ("case", "steps"),
    [
        ("cf two", [((2, 1, 6, 1), Rule("cellIs", formulas=("5",), dxf=RED, stop_if_true=True,
                                        operator="greaterThan")),
                    ((2, 2, 6, 2), Rule("expression", formulas=("$B2>3",), dxf=RED,
                                        stop_if_true=True))]),
        ("cf two same range", [((2, 1, 6, 1), Rule("duplicateValues", dxf=RED)),
                               ((2, 1, 6, 1), Rule("top10", dxf=RED, rank=2))]),
    ],
)  # fmt: skip
def test_rules_go_where_excel_puts_them(tmp_path, case, steps):
    base, out = tmp_path / "plain.xlsx", tmp_path / "out.xlsx"
    note_anchor._plain(base)
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        for box, rule in steps:
            sheet.add_conditional_format([box], rule, position="last")
        package.save(out)
    with zipfile.ZipFile(out) as z:
        sheet_xml = z.read("xl/worksheets/sheet1.xml").decode()
        styles = z.read("xl/styles.xml").decode()
    blocks, dxfs = _ops(case)
    written = "".join(re.findall(r"<conditionalFormatting\b.*?</conditionalFormatting>", sheet_xml))
    assert written == blocks
    written_dxfs = re.search(r"<dxfs\b.*?</dxfs>", styles)
    assert written_dxfs is not None
    assert written_dxfs[0] == dxfs


def test_a_rule_added_goes_after_the_sheet_s(tmp_path):
    base, first, out = tmp_path / "plain.xlsx", tmp_path / "first.xlsx", tmp_path / "out.xlsx"
    note_anchor._plain(base)
    over = Rule("cellIs", formulas=("5",), dxf=RED, operator="greaterThan")
    with xlio.edit.open(base) as package:
        package.sheet("Data").add_conditional_format([(1, 1, 6, 1)], over, position="last")
        package.save(first)
    scale = Rule(
        "colorScale",
        color_scale=ColorScale(
            (Cfvo("min"), Cfvo("max")), (xlio.Color(rgb="FFF8696B"), xlio.Color(rgb="FF63BE7B"))
        ),
    )
    with xlio.edit.open(first) as package:
        sheet = package.sheet("Data")
        sheet.add_conditional_format([(1, 2, 6, 2), (8, 2, 9, 2)], scale, position="last")
        sheet.add_conditional_format([(1, 1, 6, 1)], over, position="last")
        package.save(out)
    with xlio.open(out) as wb:
        formats = wb["Data"].conditional_formats
        dxfs = wb.styles.differential_formats
    assert [(f.sqref, [(r.type, r.priority, r.dxf_id) for r in f.rules]) for f in formats] == [
        ("A1:A6", [("cellIs", 1, 0), ("cellIs", 3, 1)]),
        ("B1:B6 B8:B9", [("colorScale", 2, None)]),
    ]
    assert dxfs[0] == dxfs[1] == RED


def test_a_format_cleared_later_in_the_edit_is_cut(tmp_path):
    base, out = tmp_path / "plain.xlsx", tmp_path / "out.xlsx"
    note_anchor._plain(base)
    rule = Rule("expression", formulas=("TRUE",),
                dxf=xlio.DifferentialFormat(font=xlio.Font(bold=True)))  # fmt: skip
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        sheet.add_conditional_format([(1, 1, 4, 1)], rule)
        sheet.add_conditional_format([(1, 2, 1, 2)], rule)
        sheet.clear_conditional_formats(1, 1, 2, 2)
        package.save(out)
    with xlio.open(out) as wb:
        assert [f.sqref for f in wb["Data"].conditional_formats] == ["A3:A4"]


@pytest.mark.parametrize(
    ("rule", "message"),
    [
        (Rule(None), "type"),
        (Rule("dataBar"), "needs its dataBar"),
        (Rule("colorScale", color_scale=ColorScale(), dxf=xlio.DifferentialFormat()), "no format"),
    ],
)
def test_rules_xlio_cannot_write_are_refused_at_the_save(tmp_path, rule, message):
    base = tmp_path / "plain.xlsx"
    note_anchor._plain(base)
    with xlio.edit.open(base) as package:
        package.sheet("Data").add_conditional_format([(1, 1, 1, 1)], rule)
        with pytest.raises(ValueError, match=message):
            package.save(tmp_path / "out.xlsx")


def test_a_rule_of_the_extension_alone_is_written_there(tmp_path):
    base, out = tmp_path / "plain.xlsx", tmp_path / "out.xlsx"
    note_anchor._plain(base)
    red = xlio.DifferentialFormat(font=xlio.Font(color=xlio.Color(rgb="FF9C0006")))
    rule = Rule("cellIs", formulas=("Lists!$A$1",), dxf=red, operator="equal", extension=True)
    with xlio.edit.open(base) as package:
        package.sheet("Data").add_conditional_format([(1, 1, 2, 1)], rule)
        package.save(out)
    with zipfile.ZipFile(out) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    assert "<conditionalFormatting" not in sheet
    assert ns.EXT_CONDITIONAL_FORMATTINGS in sheet
    with xlio.open(out) as wb:
        (read,) = wb["Data"].conditional_formats
    assert read.extension
    assert read.sqref == "A1:A2"
    (got,) = read.rules
    assert (got.type, got.priority, got.formulas, got.operator, got.dxf) == (
        "cellIs", 1, ("Lists!$A$1",), "equal", red)  # fmt: skip


UI = {"windows": CAPTURES / "windows" / "cf_ui.tsv", "mac": CAPTURES / "cf_ui.tsv"}


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize(
    ("case", "boxes"),
    [("one beside", [(1, 2, 6, 2)]), ("two beside", [(1, 2, 6, 2), (1, 3, 6, 3)]),
     ("same range", [(1, 1, 6, 1)])],
)  # fmt: skip
def test_rules_go_where_the_new_rule_dialog_puts_them(tmp_path, platform, case, boxes):
    """Both platforms alike; the Mac's save also numbers the stored rule's format anew."""
    from capture import cf_ui

    rows = [line.split("\t") for line in UI[platform].read_text(encoding="utf-8").splitlines()]
    found = {(r[1], r[2]): r[3] for r in rows if len(r) > 3 and r[0] == case}
    blocks = "".join(v for (kind, index), v in sorted(found.items())
                     if kind == "sheet" and index.startswith("conditionalFormatting")
                     and v != "absent")  # fmt: skip
    scale = re.search(r"<cfRule type=\"colorScale\".*?</cfRule>", blocks)
    assert scale is not None
    (rule,) = read_conditional_formats(
        [_element(f'<conditionalFormatting sqref="B1">{scale[0]}</conditionalFormatting>')], [], []
    )[0].rules
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    cf_ui._base(base)
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        for box in boxes:
            sheet.add_conditional_format([box], rule)
        package.save(out)
    with zipfile.ZipFile(out) as z:
        sheet_xml = z.read("xl/worksheets/sheet1.xml").decode()
    written = "".join(re.findall(r"<conditionalFormatting\b.*?</conditionalFormatting>", sheet_xml))
    if platform == "mac":
        blocks, written = (re.sub(r' dxfId="\d+"', "", x) for x in (blocks, written))
    assert written == blocks


def test_a_position_is_checked(tmp_path):
    base = tmp_path / "plain.xlsx"
    note_anchor._plain(base)
    rule = Rule("expression", formulas=("TRUE",), dxf=RED)
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        with pytest.raises(ValueError, match="not a position"):
            sheet.add_conditional_format([(1, 1, 1, 1)], rule, position="top")  # type: ignore[arg-type]
        sheet.add_conditional_format([(1, 1, 1, 1)], rule)
        with pytest.raises(ValueError, match="one position"):
            sheet.add_conditional_format([(2, 1, 2, 1)], rule, position="last")


def test_a_rule_s_format_from_a_change_is_excel_s(tmp_path):
    from xlio.edit import Change

    base, out = tmp_path / "plain.xlsx", tmp_path / "out.xlsx"
    note_anchor._plain(base)
    with xlio.edit.open(base) as package:
        red = package.styles.differential(Change(color="9C0006", fill="FFC7CE"))
        rule = Rule("cellIs", formulas=("5",), dxf=red, operator="greaterThan")
        sheet = package.sheet("Data")
        sheet.add_conditional_format([(1, 1, 6, 1)], rule)
        sheet.add_conditional_format([(1, 2, 6, 2)], rule)
        package.save(out)
    with zipfile.ZipFile(out) as z:
        styles = z.read("xl/styles.xml").decode()
    # Excel's Light Red Fill with Dark Red Text, each rule its own (capture add_parts)
    one = (
        '<dxf><font><color rgb="FF9C0006"/></font>'
        '<fill><patternFill><bgColor rgb="FFFFC7CE"/></patternFill></fill></dxf>'
    )
    assert styles.count(one) == 2
    captured = (Path(__file__).parent / "captures" / "add_parts.tsv").read_text(encoding="utf-8")
    assert one in captured


def test_a_change_s_other_parts_as_a_differential_format():
    from xlio.edit import Change

    with xlio.edit.open(Path(__file__).parent / "files" / "excel" / "style_base.xlsx") as package:
        d = package.styles.differential(
            Change(bold=True, underline="double", number_format="0.0%",
                   borders={"bottom": ("thin", "FF0000")}, fill="00FF00", fill_pattern="gray125")
        )  # fmt: skip
    assert d.font is not None
    assert (d.font.bold, d.font.underline, d.font.color) == (True, "double", None)
    assert d.number_format == "0.0%"
    assert d.fill == xlio.PatternFill("gray125", xlio.Color(rgb="FF00FF00"), None)
    assert d.border is not None
    assert d.border.bottom == xlio.BorderSide("thin", xlio.Color(rgb="FFFF0000"))
    assert d.alignment is None
