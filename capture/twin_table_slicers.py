"""The source ``table_slicers`` of ``capture/binary_twins.py pivots``: a table with two slicers.

Built by XlsxWriter, the slicers and their caches written into the file.
"""

from __future__ import annotations

import datetime
from collections.abc import Callable, Sequence
from pathlib import Path

from capture.twin_layouts import rewrite

_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_SLICER = "http://schemas.microsoft.com/office/2007/relationships/slicer"
_NAMES = ("Kind", "Color")
_FRAME = (
    "<xdr:twoCellAnchor><xdr:from><xdr:col>{left}</xdr:col><xdr:colOff>0</xdr:colOff>"
    "<xdr:row>8</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>{right}</xdr:col>"
    "<xdr:colOff>0</xdr:colOff><xdr:row>20</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>"
    '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006">'
    '<mc:Choice xmlns:sle15="http://schemas.microsoft.com/office/drawing/2012/slicer" '
    'Requires="sle15"><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>'
    '<xdr:cNvPr id="{id}" name="{name}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>'
    '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData '
    'uri="http://schemas.microsoft.com/office/drawing/2010/slicer"><sle:slicer '
    'xmlns:sle="http://schemas.microsoft.com/office/drawing/2010/slicer" name="{name}"/>'
    "</a:graphicData></a:graphic></xdr:graphicFrame></mc:Choice></mc:AlternateContent>"
    "<xdr:clientData/></xdr:twoCellAnchor>"
)


def _before(end: str, held: str) -> Callable[[str], str]:
    """A change that puts ``held`` before the last tag ``end``."""
    return lambda text: text.replace(end, held + end)


def _links(kind: str, targets: Sequence[str]) -> Callable[[str], str]:
    return _before(
        "</Relationships>",
        "".join(
            f'<Relationship Id="rId9{k}" Type="{kind}" Target="{target}"/>'
            for k, target in enumerate(targets)
        ),
    )


def _extension(uri: str, spaces: str, held: str) -> str:
    return f'<extLst><ext uri="{{{uri}}}" {spaces}>{held}</ext></extLst>'


def _cache(name: str, column: int, more: str = "") -> str:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<slicerCacheDefinition '
        f'xmlns="{_X14}" xmlns:x="{_MAIN}" name="Slicer_{name}" sourceName="{name}"><extLst>'
        f'<x:ext uri="{{2F2917AC-EB37-4324-AD4E-5DD8C200BD13}}" xmlns:x15="{_X15}">'
        f'<x15:tableSlicerCache tableId="1" column="{column}"{more}/></x:ext></extLst>'
        "</slicerCacheDefinition>"
    )


def table_slicers(path: Path) -> None:
    """A slicer on each of two columns, their items in different orders."""
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    wb.set_properties({"created": datetime.datetime(2026, 1, 1)})
    ws = wb.add_worksheet("Things")
    ws.insert_textbox("F2", "here")
    rows = [["bolt", "red", 1], ["nut", "blue", 2], ["bolt", "blue", 3], ["screw", "red", 4]]
    heads = [{"header": name} for name in (*_NAMES, "Count")]
    ws.add_table(0, 0, len(rows), 2, {"name": "Things", "columns": heads, "data": rows})
    for name in _NAMES:
        wb.define_name(f"Slicer_{name}", "=#N/A")
    wb.close()

    parts = [("slicers/slicer1", ""), ("slicerCaches/slicerCache1", "Cache"),
             ("slicerCaches/slicerCache2", "Cache")]  # fmt: skip
    types = "".join(
        f'<Override PartName="/xl/{part}.xml" '
        f'ContentType="application/vnd.ms-excel.slicer{kind}+xml"/>'
        for part, kind in parts
    )
    caches = "".join(f'<x14:slicerCache r:id="rId9{k}"/>' for k in range(2))
    book = _extension(
        "46BE6895-7355-4a93-B00E-2C351335B9C9", f'xmlns:x15="{_X15}"',
        f'<x15:slicerCaches xmlns:x14="{_X14}">{caches}</x15:slicerCaches>',
    )  # fmt: skip
    sheet = _extension(
        "3A4CF648-6AED-40f4-86FF-DC5316D8AED3", f'xmlns:x15="{_X15}"',
        f'<x14:slicerList xmlns:x14="{_X14}"><x14:slicer r:id="rId90"/></x14:slicerList>',
    )  # fmt: skip
    frames = "".join(
        _FRAME.format(name=name, id=5 + k, left=4 + 3 * k, right=7 + 3 * k)
        for k, name in enumerate(_NAMES)
    )
    slicers = "".join(
        f'<slicer name="{name}" cache="Slicer_{name}" caption="{name}" rowHeight="241300"/>'
        for name in _NAMES
    )
    rewrite(path, {
        "[Content_Types].xml": _before("</Types>", types),
        "xl/workbook.xml": _before("</workbook>", book),
        "xl/_rels/workbook.xml.rels": _links(
            _SLICER + "Cache", [f"slicerCaches/slicerCache{k}.xml" for k in (1, 2)]),
        "xl/worksheets/sheet1.xml": _before("</worksheet>", sheet),
        "xl/worksheets/_rels/sheet1.xml.rels": _links(_SLICER, ["../slicers/slicer1.xml"]),
        "xl/drawings/drawing1.xml": _before("</xdr:wsDr>", frames),
        "xl/slicers/slicer1.xml": f'<slicers xmlns="{_X14}">{slicers}</slicers>',
        "xl/slicerCaches/slicerCache1.xml": _cache("Kind", 1),
        "xl/slicerCaches/slicerCache2.xml": _cache(
            "Color", 2, ' sortOrder="descending" customListSort="0" crossFilter="none"'),
    })  # fmt: skip
