"""Sparkline groups: read from a sheet's extension, and added through ``xlio.edit.Sheet``.

Excel's saved forms come from capture ``sparkline_add`` (both platforms, the same bytes but for
the revision ids): each case's bases are rebuilt here, the groups added as Excel's dialog made
them, and the sheet's sparkline extension compared with Excel's.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")
from capture import sparkline_add

import xlio
import xlio.edit
from xlio import Color, SparklineGroup
from xlio._types import cell_ref

CAPTURES = Path(__file__).parent / "captures"
URI = "{05C60535-1F16-4fd2-B633-F4F36F0B64E0}"
CF_URI = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}"
_UID = re.compile(r'xr2:uid="\{[0-9A-F-]{36}\}"')


def _rows(path: Path) -> dict[tuple[str, str], str]:
    out = {}
    for line in path.read_text(encoding="utf-8").splitlines():
        if line.startswith("#") or line.startswith("case\t"):
            continue
        case, _, index, xml = line.split("\t")
        out[case, index] = xml
    return out


MAC = _rows(CAPTURES / "sparkline_add.tsv")
WINDOWS = _rows(CAPTURES / "windows" / "sparkline_add.tsv")


def _entry(xml: str) -> str:
    """The sparkline entry of a sheet's text, its revision ids made alike."""
    m = re.search(r'<ext uri="' + re.escape(URI) + r'".*?</ext>', xml)
    assert m is not None
    return _UID.sub('xr2:uid="{ID}"', m[0])


def _base(tmp_path: Path, base: str) -> Path:
    """The capture's base, its root declaring what Excel's saved root declares."""
    path = tmp_path / f"{base}.xlsx"
    sparkline_add.BASES[base](path)
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    root = MAC["line", "worksheet"].encode()
    for name in ("xl/worksheets/sheet1.xml", "xl/worksheets/sheet2.xml"):
        parts[name] = re.sub(rb"<worksheet\b[^>]*>", root, parts[name], count=1)
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)
    return path


def _ref(text: str) -> xlio.CellRef:
    ref = cell_ref(text)
    assert ref is not None
    return ref


def _cells(location: str) -> list[tuple[int, int]]:
    first, _, last = location.partition(":")
    a, b = _ref(first), _ref(last or first)
    return [(r, c) for r in range(a.row, b.row + 1) for c in range(a.column, b.column + 1)]


def _group(kind: str, location: str, data: str) -> SparklineGroup:
    """The group Excel's dialog makes: one sparkline per row of data (per column for a row)."""
    sheet, _, ref = data.rpartition("!")
    sheet = sheet or "Data"
    a, _, b = ref.partition(":")
    top, bottom = _ref(a), _ref(b or a)
    cells = _cells(location)
    row_of_cells = len({r for r, _ in cells}) == 1 and len(cells) > 1
    pairs = []
    for k, (r, c) in enumerate(cells):
        if row_of_cells:
            col = _letters(top.column + k)
            f = f"{sheet}!{col}{top.row}:{col}{bottom.row}"
        else:
            row = top.row + k
            f = f"{sheet}!{_letters(top.column)}{row}:{_letters(bottom.column)}{row}"
        pairs.append((f, f"{_letters(c)}{r}"))
    kinds = {"line": "line", "column": "column", "win_loss": "stacked"}
    return SparklineGroup(tuple(pairs), kinds[kind], negative=kind == "win_loss")  # type: ignore[arg-type]


def _letters(column: int) -> str:
    out = ""
    while column:
        column, rest = divmod(column - 1, 26)
        out = chr(65 + rest) + out
    return out


def test_mac_and_windows_write_the_same_groups():
    for case in sparkline_add.CASES:
        assert _entry(MAC[case, "extLst"]) == _entry(WINDOWS[case, "extLst"]), case


@pytest.mark.parametrize("case", list(sparkline_add.CASES))
def test_a_group_is_written_as_excel_writes_it(tmp_path, case):
    base, groups = sparkline_add.CASES[case]
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(_base(tmp_path, base)) as package:
        sheet = package.sheet("Data")
        for kind, location, data in groups:
            sheet.add_sparkline_group(_group(kind, location, data))
        package.save(out)
    with zipfile.ZipFile(out) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    assert _entry(xml) == _entry(WINDOWS[case, "extLst"])
    tail = xml[xml.index("</sheetData>") :]
    uris = re.findall(r'<ext\b[^>]*\buri="([^"]*)"', tail)
    expected = re.findall(r'<ext\b[^>]*\buri="([^"]*)"', WINDOWS[case, "extLst"])
    assert [u for u in uris if u in (URI, CF_URI)] == [u for u in expected if u in (URI, CF_URI)]


def test_excel_s_group_is_read():
    path_xml = WINDOWS["win loss", "extLst"]
    group = _read_from(path_xml)
    assert group.type == "stacked"
    assert group.negative
    assert not group.markers
    assert group.display_empty_cells_as == "gap"
    assert group.color_series == Color(rgb="FF376092")
    assert group.color_axis == Color(rgb="FF000000")
    assert group.color_low == Color(rgb="FFD00000")
    assert group.sparklines[0] == ("Data!B2:D2", "G2")
    assert group == SparklineGroup(group.sparklines, "stacked", negative=True)


def _read_from(ext_lst: str) -> SparklineGroup:
    import xml.etree.ElementTree as ET

    from xlio._sparklines import read_sparkline_groups

    wrapped = ext_lst.replace(
        "<extLst>",
        '<extLst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" '
        'xmlns:xr2="http://schemas.microsoft.com/office/spreadsheetml/2015/revision2">',
        1,
    )
    root = ET.fromstring(wrapped)
    (group,) = read_sparkline_groups([(e.get("uri", ""), e) for e in root])
    return group


def test_absent_attributes_read_at_the_schema_s_defaults():
    group = _read_from(
        f'<extLst><ext uri="{URI}" xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml'
        '/2009/9/main"><x14:sparklineGroups xmlns:xm="http://schemas.microsoft.com/office/excel'
        '/2006/main"><x14:sparklineGroup><x14:sparklines><x14:sparkline><xm:sqref>A1</xm:sqref>'
        "</x14:sparkline></x14:sparklines></x14:sparklineGroup></x14:sparklineGroups></ext>"
        "</extLst>"
    )
    assert group.sparklines == (("", "A1"),)
    assert group.display_empty_cells_as == "zero"
    assert group.line_weight == 0.75
    assert group.color_series is None
    assert group.color_low is None


def test_every_field_is_written_and_read_back(tmp_path):
    group = SparklineGroup(
        (("'Sales data'!B2:D2", "G2"), ("Data!B3:D3", "G3")),
        "column",
        date_axis=True,
        date_axis_formula="Data!B1:D1",
        display_empty_cells_as="span",
        markers=True, high=True, low=True, first=True, last=True, negative=True,
        display_x_axis=True, display_hidden=True, right_to_left=True,
        min_axis_type="custom", max_axis_type="group", manual_min=-2.5, manual_max=10,
        line_weight=1.5,
        color_series=Color(theme=4, tint=-0.499984740745262), color_axis=None,
    )  # fmt: skip
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(_base(tmp_path, "plain")) as package:
        package.sheet("Data").add_sparkline_group(group)
        package.save(out)
    with xlio.open(out) as wb:
        (read,) = wb["Data"].sparkline_groups
        assert URI in [e.uri for e in wb["Data"].extensions]
    assert read == group


def test_a_later_group_goes_before_the_sheet_s(tmp_path):
    first, out = tmp_path / "first.xlsx", tmp_path / "out.xlsx"
    with xlio.edit.open(_base(tmp_path, "plain")) as package:
        package.sheet("Data").add_sparkline_group(SparklineGroup((("Data!B2:D2", "G2"),)))
        package.save(first)
    with xlio.edit.open(first) as package:
        sheet = package.sheet("Data")
        sheet.add_sparkline_group(SparklineGroup((("Data!B3:D3", "G3"),), "column"))
        sheet.add_sparkline_group(SparklineGroup((("Data!B4:D4", "G4"),), "stacked"))
        package.save(out)
    with zipfile.ZipFile(out) as z:
        assert z.read("xl/worksheets/sheet1.xml").decode().count(URI) == 1
    with xlio.open(out) as wb:
        assert [g.type for g in wb["Data"].sparkline_groups] == ["stacked", "column", "line"]


def test_no_revision_id_where_the_sheet_declares_none(tmp_path):
    base, out = tmp_path / "plain.xlsx", tmp_path / "out.xlsx"
    sparkline_add.BASES["plain"](base)
    with xlio.edit.open(base) as package:
        package.sheet("Data").add_sparkline_group(SparklineGroup((("Data!B2:D2", "G2"),)))
        package.save(out)
    with zipfile.ZipFile(out) as z:
        xml = z.read("xl/worksheets/sheet1.xml").decode()
    assert '<x14:sparklineGroup displayEmptyCellsAs="gap">' in xml
    assert "xr2:" not in xml


def test_what_is_refused(tmp_path):
    base = _base(tmp_path, "plain")
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        with pytest.raises(ValueError, match="needs a sparkline"):
            sheet.add_sparkline_group(SparklineGroup())
        with pytest.raises(ValueError, match="one cell"):
            sheet.add_sparkline_group(SparklineGroup((("Data!B2:D2", "G2:G3"),)))
        sheet.add_sparkline_group(SparklineGroup((("Data!B2:D2", "G2"),)))
        with pytest.raises(ValueError, match="has a sparkline already"):
            sheet.add_sparkline_group(SparklineGroup((("Data!B3:D3", "$G$2"),)))
        package.save(tmp_path / "first.xlsx")
    with xlio.edit.open(tmp_path / "first.xlsx") as package:
        package.sheet("Data").add_sparkline_group(SparklineGroup((("Data!B3:D3", "g2"),)))
        with pytest.raises(ValueError, match="has a sparkline already"):
            package.save(tmp_path / "out.xlsx")
