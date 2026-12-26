"""Workbooks saved by Excel for the tests: tables and filters, conditional formats, drawings, notes,
and what `patch` must preserve (dynamic arrays, sparklines, validation, controls, external links),
shapes in each fill, outline, arrowhead and effect, text boxes in each text form, form
controls of each kind, and a slicer and a timeline in a custom style.

    uv run python -m capture.fixtures save [NAME ...]
    uv run python -m capture.fixtures adopt FILE NAME [PART ...]
    uv run python -m capture.fixtures rework NAME [PART ...]

XlsxWriter builds each workbook in Excel's container; Excel opens it with alerts off and saves a
copy (``save_copy.applescript``). The copy is stripped of what would name the machine or the
person (``x15ac:absPath``, ``cp:lastModifiedBy``), checked for home-directory paths, and written to
``tests/files/excel/NAME.xlsx``. The tests read what Excel wrote; nothing here is a reading rule.

``adopt`` takes a workbook a person made in Excel by hand (what no script reaches: threaded
comments, icons, pictures in cells, a VBA project) from Excel's documents folder or the capture
folder inside it (or, made in Excel for Windows, from the Downloads folder), without opening
it, and keeps its extension (``.xlsx`` or ``.xlsm``). Beside the stripping above, it makes the
threaded-comment people anonymous (``Writer``, provider ``None``, as Excel writes a person who
is not signed in), drops ``dc:creator``, and replaces each PART named, a PNG with a solid-color
one of the same size, for an image that could identify someone. A bare file name is looked for
in Excel's documents folder.

Run it only while Excel is running and answers AppleScript, no other capture is running, and no
test or run is feeding crafted input to the reader (CAPTURING.md).
"""

from __future__ import annotations

import io
import re
import struct
import zipfile
import zlib
from collections.abc import Callable
from pathlib import Path
from typing import TYPE_CHECKING

from capture import binary_parts, cli, vba
from capture.excel import refuse_open_workbooks
from capture.identity import anonymous_package
from capture.paths import HOME_PATH, LOGIN
from capture.probe import CONTAINER, ROOT, save_copy

if TYPE_CHECKING:  # the tests import strip() where it is not installed
    import xlsxwriter

OUTPUT = ROOT / "tests" / "files" / "excel"
DOWNLOADS = Path.home() / "Downloads"


def png(width: int, height: int, rgb: tuple[int, int, int]) -> bytes:
    """A solid-color PNG, built here so no image file is needed."""

    def chunk(kind: bytes, data: bytes) -> bytes:
        body = kind + data
        return struct.pack(">I", len(data)) + body + struct.pack(">I", zlib.crc32(body))

    row = b"\x00" + bytes(rgb) * width
    return (
        b"\x89PNG\r\n\x1a\n"
        + chunk(b"IHDR", struct.pack(">IIBBBBB", width, height, 8, 2, 0, 0, 0))
        + chunk(b"IDAT", zlib.compress(row * height))
        + chunk(b"IEND", b"")
    )


def tables(wb: xlsxwriter.Workbook) -> None:
    """A sheet autofilter with a criterion; tables with and without style, totals, buttons."""
    ws = wb.add_worksheet("Filters")
    rows = [["Region", "Units", "Price"], ["East", 10, 2.5], ["West", 20, 3.0], ["East", 5, 4.0]]
    for r, row in enumerate(rows):
        ws.write_row(r, 0, row)
    ws.autofilter("A1:C4")
    ws.filter_column("A", "x == East")
    ws.set_row(2, None, None, {"hidden": True})  # West, hidden by the filter
    data = [[1, 10], [2, 20], [3, 30]]
    ws.add_table(
        "E1:F5",
        {
            "name": "Sales",
            "data": data,
            "style": "Table Style Medium 2",
            "total_row": True,
            "columns": [{"header": "Id"}, {"header": "Amount", "total_function": "sum"}],
        },
    )
    ws.add_table(
        "H1:I4",
        {
            "name": "Plain",
            "data": data,
            "style": None,
            "autofilter": False,
            "banded_rows": False,
            "first_column": True,
        },
    )
    ws.add_table(
        "K1:L4",
        {"name": "NoHeader", "data": data, "header_row": False, "style": "Table Style Light 9"},
    )


def conditional(wb: xlsxwriter.Workbook) -> None:
    """One rule of each kind Excel 2007 had, data bars in Excel 2010's form, and stacking."""
    ws = wb.add_worksheet("Rules")
    for r in range(10):
        ws.write_row(r, 0, [r + 1, 10 - r, (r * 7) % 5, f"item {r % 3}", r * 1.5])
    red = wb.add_format({"bg_color": "#FFC7CE", "font_color": "#9C0006", "bold": True})
    green = wb.add_format({"bg_color": "#C6EFCE", "font_size": 14})
    fmt = ws.conditional_format
    fmt("A1:A10", {"type": "cell", "criteria": ">", "value": 5, "format": red})
    fmt("A1:A10", {"type": "cell", "criteria": "between", "minimum": 2, "maximum": 4,
                   "format": green, "stop_if_true": True})  # fmt: skip
    fmt("B1:B10", {"type": "3_color_scale"})
    fmt("C1:C10", {"type": "data_bar", "data_bar_2010": True, "bar_negative_color": "#FF0000"})
    fmt("E1:E10", {"type": "data_bar", "data_bar_2010": False})
    fmt("C1:C10", {"type": "icon_set", "icon_style": "3_traffic_lights"})
    fmt("D1:D10", {"type": "text", "criteria": "containing", "value": "item 1", "format": red})
    fmt("D1:D10", {"type": "duplicate", "format": green})
    fmt("E1:E10", {"type": "top", "value": 3, "format": red})
    fmt("E1:E10", {"type": "average", "criteria": "above", "format": green})
    fmt("A1:E10", {"type": "formula", "criteria": "=MOD(ROW(),4)=0", "format": green})
    fmt("F1:F10", {"type": "blanks", "format": red})


def drawings(wb: xlsxwriter.Workbook) -> None:
    """Pictures under each anchoring, a text box, a chart."""
    ws = wb.add_worksheet("Drawings")
    ws.write_column("A1", [3, 5, 2, 8])
    image = io.BytesIO(png(40, 20, (30, 90, 200)))
    for row, position in ((1, 1), (8, 2), (15, 3)):
        ws.insert_image(
            row, 2, f"blue{position}.png",
            {"image_data": image, "object_position": position, "x_offset": 5,
             "y_offset": 3, "description": f"anchor {position}"},
        )  # fmt: skip
    ws.insert_textbox("F2", "A text box", {"width": 160, "height": 60, "object_position": 1})
    chart = wb.add_chart({"type": "column"})
    chart.add_series({"values": "=Drawings!$A$1:$A$4"})
    ws.insert_chart("F8", chart, {"x_scale": 0.5, "y_scale": 0.5})


def notes(wb: xlsxwriter.Workbook) -> None:
    """Notes: one shown, one hidden, one with its own size and author."""
    ws = wb.add_worksheet("Notes")
    ws.write_column("A1", ["shown", "hidden", "sized"])
    ws.write_comment("B1", "A note that is shown", {"visible": True, "author": "Writer"})
    ws.write_comment("B2", "A hidden note", {"author": "Writer"})
    ws.write_comment("B3", "A wide note", {"x_scale": 2, "y_scale": 0.5, "color": "#C6EFCE"})


def preserve(wb: xlsxwriter.Workbook) -> None:
    """What ``patch`` must leave alone: a dynamic array, sparklines, validation (a list from
    another sheet among them), an in-cell checkbox and a form-control button."""
    ws = wb.add_worksheet("Data")
    lists = wb.add_worksheet("Lists")
    lists.write_column("A1", ["north", "south", "east"])
    ws.write_column("A1", [4, 1, 5, 2, 3])
    ws.write_dynamic_array_formula("C1:C5", "=SORT(A1:A5)")
    ws.add_sparkline("E1", {"range": "Data!A1:A5", "markers": True})
    ws.add_sparkline("E2", {"range": "Data!A1:A5", "type": "column"})
    ws.data_validation("B1", {"validate": "list", "source": ["a", "b", "c"]})
    ws.data_validation("B2", {"validate": "list", "source": "=Lists!$A$1:$A$3"})
    ws.data_validation("B3", {"validate": "integer", "criteria": "between", "minimum": 1,
                              "maximum": 10, "input_message": "1 to 10"})  # fmt: skip
    ws.insert_checkbox("F1", True)
    ws.insert_button("G2", {"caption": "Press", "width": 80, "height": 30})


def links(wb: xlsxwriter.Workbook) -> None:
    """A formula reading another workbook, for Excel to keep as an external link."""
    ws = wb.add_worksheet("Links")
    ws.write_formula("A1", "=[other.xlsx]Sheet1!$A$1", None, 7)
    ws.write("B1", 1)


SHAPES_XDR = "http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing"
SHAPES_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
SHAPES_R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
SHAPE_CASES: list[tuple[str, str, str]] = [
    # (name, element: sp or cxnSp, the shape properties after a:xfrm)
    (
        "solid rect",
        "sp",
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '<a:solidFill><a:srgbClr val="4472C4"/></a:solidFill>'
        '<a:ln w="9525"><a:solidFill><a:srgbClr val="1F3864"/></a:solidFill>'
        '<a:prstDash val="dash"/></a:ln>',
    ),
    (
        "round rect",
        "sp",
        '<a:prstGeom prst="roundRect"><a:avLst><a:gd name="adj" fmla="val 25000"/></a:avLst>'
        '</a:prstGeom><a:solidFill><a:schemeClr val="accent2"><a:lumMod val="75000"/></a:schemeClr>'
        "</a:solidFill>",
    ),
    (
        "ellipse",
        "sp",
        '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:noFill/>'
        '<a:ln w="38100" cap="rnd" cmpd="dbl" algn="in"><a:solidFill><a:sysClr val="windowText" '
        'lastClr="000000"/></a:solidFill><a:round/></a:ln>',
    ),
    (
        "arrow line",
        "cxnSp",
        '<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>'
        '<a:ln w="19050" cap="flat"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill>'
        '<a:prstDash val="sysDot"/><a:miter lim="800000"/>'
        '<a:headEnd type="triangle" w="med" len="lg"/><a:tailEnd type="stealth" w="sm" len="sm"/>'
        "</a:ln>",
    ),
    (
        "plain line",
        "sp",
        '<a:prstGeom prst="line"><a:avLst/></a:prstGeom>'
        '<a:ln w="76200"><a:solidFill><a:prstClr val="black"/></a:solidFill><a:bevel/>'
        '<a:tailEnd type="oval"/></a:ln>',
    ),
    (
        "pattern",
        "sp",
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '<a:pattFill prst="pct50"><a:fgClr><a:srgbClr val="FF0000"/></a:fgClr>'
        '<a:bgClr><a:srgbClr val="FFFFFF"/></a:bgClr></a:pattFill><a:ln><a:noFill/></a:ln>',
    ),
    (
        "linear gradient",
        "sp",
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '<a:gradFill flip="none" rotWithShape="1"><a:gsLst>'
        '<a:gs pos="0"><a:srgbClr val="FFFF00"/></a:gs>'
        '<a:gs pos="50000"><a:srgbClr val="00B050"/></a:gs>'
        '<a:gs pos="100000"><a:srgbClr val="0070C0"><a:alpha val="60000"/></a:srgbClr></a:gs>'
        '</a:gsLst><a:lin ang="5400000" scaled="1"/><a:tileRect/></a:gradFill>',
    ),
    (
        "path gradient",
        "sp",
        '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
        '<a:gradFill rotWithShape="1"><a:gsLst>'
        '<a:gs pos="0"><a:srgbClr val="FFFFFF"/></a:gs>'
        '<a:gs pos="100000"><a:srgbClr val="7030A0"/></a:gs>'
        '</a:gsLst><a:path path="circle"><a:fillToRect l="50000" t="50000" r="50000" b="50000"/>'
        "</a:path></a:gradFill>",
    ),
    (
        "shadow",
        "sp",
        '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'
        '<a:solidFill><a:srgbClr val="FFC000"/></a:solidFill>'
        '<a:effectLst><a:outerShdw blurRad="38100" dist="25400" dir="2700000" algn="tl" '
        'rotWithShape="0"><a:prstClr val="black"><a:alpha val="40000"/></a:prstClr></a:outerShdw>'
        "</a:effectLst>",
    ),
    (
        "effects",
        "sp",
        '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom>'
        '<a:solidFill><a:srgbClr val="5B9BD5"/></a:solidFill>'
        '<a:effectLst><a:glow rad="63500"><a:schemeClr val="accent1"><a:alpha val="40000"/>'
        '</a:schemeClr></a:glow><a:outerShdw blurRad="50800" dist="38100" dir="5400000" '
        'sx="90000" sy="90000" algn="t" rotWithShape="0"><a:srgbClr val="000000">'
        '<a:alpha val="43137"/></a:srgbClr></a:outerShdw><a:softEdge rad="31750"/></a:effectLst>',
    ),
    (
        "custom",
        "sp",
        '<a:custGeom><a:avLst/><a:gdLst/><a:ahLst/><a:cxnLst/><a:rect l="0" t="0" r="r" b="b"/>'
        '<a:pathLst><a:path w="100" h="100"><a:moveTo><a:pt x="0" y="100"/></a:moveTo>'
        '<a:lnTo><a:pt x="50" y="0"/></a:lnTo><a:lnTo><a:pt x="100" y="100"/></a:lnTo><a:close/>'
        "</a:path></a:pathLst></a:custGeom>"
        '<a:solidFill><a:srgbClr val="70AD47"/></a:solidFill>',
    ),
    (
        "arrow preset",
        "sp",
        '<a:prstGeom prst="rightArrow"><a:avLst><a:gd name="adj1" fmla="val 50000"/>'
        '<a:gd name="adj2" fmla="val 30000"/></a:avLst></a:prstGeom>'
        '<a:solidFill><a:srgbClr val="ED7D31"/></a:solidFill>',
    ),
    ("styled", "sp", '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom>'),
]
"""The shapes of the ``shapes`` fixture, one per case, a row band each; ``styled`` has only a
theme style reference (``xdr:style``), the macro and the link are on ``solid rect``."""
STYLE = (
    '<xdr:style><a:lnRef idx="2"><a:schemeClr val="accent1"><a:shade val="50000"/></a:schemeClr>'
    '</a:lnRef><a:fillRef idx="1"><a:schemeClr val="accent1"/></a:fillRef>'
    '<a:effectRef idx="0"><a:schemeClr val="accent1"/></a:effectRef>'
    '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></xdr:style>'
)


def _shapes_drawing() -> tuple[bytes, bytes]:
    """The ``shapes`` fixture's drawing part and its relationships."""
    anchors = []
    for k, (name, tag, props) in enumerate(SHAPE_CASES):
        row = 1 + 4 * k
        nv = "nvSpPr" if tag == "sp" else "nvCxnSpPr"
        cnv = "cNvSpPr" if tag == "sp" else "cNvCxnSpPr"
        link = '<a:hlinkClick r:id="rId1"/>' if name == "solid rect" else ""
        macro = ' macro="[0]!ShapeClicked"' if name == "solid rect" else ' macro=""'
        style = STYLE if name == "styled" else ""
        anchors.append(
            f"<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff>"
            f"<xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to>"
            f"<xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row + 3}</xdr:row>"
            f"<xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:{tag}{macro}><xdr:{nv}>"
            f'<xdr:cNvPr id="{k + 2}" name="{name}">{link}</xdr:cNvPr><xdr:{cnv}/></xdr:{nv}>'
            f'<xdr:spPr><a:xfrm><a:off x="609600" y="{190500 * row}"/>'
            f'<a:ext cx="1828800" cy="571500"/></a:xfrm>{props}</xdr:spPr>{style}'
            f"</xdr:{tag}><xdr:clientData/></xdr:twoCellAnchor>"
        )
    drawing = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<xdr:wsDr xmlns:xdr="{SHAPES_XDR}" xmlns:a="{SHAPES_A}" xmlns:r="{SHAPES_R}">'
        + "".join(anchors)
        + "</xdr:wsDr>"
    )
    rels = (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
        '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/'
        'relationships/hyperlink" Target="https://example.com/shapes" TargetMode="External"/>'
        "</Relationships>"
    )
    return drawing.encode(), rels.encode()


def shapes(wb: xlsxwriter.Workbook) -> None:
    """Shapes and connectors in each fill, outline, arrowhead and effect."""
    ws = wb.add_worksheet("Shapes")
    ws.insert_textbox("B2", "replaced")
    for k, (name, _, _) in enumerate(SHAPE_CASES):
        ws.write(1 + 4 * k, 0, name)


def _shapes_rewrite(data: bytes) -> bytes:
    """XlsxWriter's workbook with its drawing replaced by the shapes' own."""
    drawing, rels = _shapes_drawing()
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = drawing if info.filename == "xl/drawings/drawing1.xml" else src.read(info)
            dst.writestr(info.filename, body, compress_type=zipfile.ZIP_DEFLATED)
        dst.writestr("xl/drawings/_rels/drawing1.xml.rels", rels)
    return out.getvalue()


TEXT_CASES: list[tuple[str, str, str]] = [
    # (name, the shape's textlink, its txBody's content)
    (
        "plain",
        "",
        '<a:bodyPr vertOverflow="clip" wrap="square" rtlCol="0" anchor="t"/><a:lstStyle/>'
        '<a:p><a:r><a:rPr lang="en-US" sz="1100"/><a:t>Plain text</a:t></a:r></a:p>',
    ),
    (
        "insets",
        "",
        '<a:bodyPr lIns="0" tIns="45720" rIns="182880" bIns="0" anchor="ctr" anchorCtr="1"/>'
        '<a:lstStyle/><a:p><a:pPr algn="ctr"/><a:r><a:rPr lang="en-US" sz="1400" b="1" i="1" '
        'u="sng" strike="sngStrike"><a:solidFill><a:srgbClr val="C00000"/></a:solidFill>'
        '<a:latin typeface="Arial"/><a:ea typeface="MS Gothic"/><a:cs typeface="Arial"/></a:rPr>'
        "<a:t>Bold red</a:t></a:r></a:p>",
    ),
    (
        "vertical",
        "",
        '<a:bodyPr vert="vert270" rot="5400000" upright="1" horzOverflow="overflow" '
        'vertOverflow="overflow" wrap="none" anchor="b"/><a:lstStyle/>'
        '<a:p><a:r><a:rPr lang="en-US" sz="1000"/><a:t>Turned</a:t></a:r></a:p>',
    ),
    (
        "shape autofit",
        "",
        '<a:bodyPr wrap="square"><a:spAutoFit/></a:bodyPr><a:lstStyle/>'
        '<a:p><a:r><a:rPr lang="en-US" sz="1100"/><a:t>Grows</a:t></a:r></a:p>',
    ),
    (
        "text autofit",
        "",
        '<a:bodyPr numCol="2" spcCol="91440"><a:normAutofit fontScale="62500" '
        'lnSpcReduction="20000"/></a:bodyPr><a:lstStyle/>'
        '<a:p><a:r><a:rPr lang="en-US" sz="1800"/>'
        "<a:t>Shrunk text in two columns</a:t></a:r></a:p>",
    ),
    (
        "paragraphs",
        "",
        '<a:bodyPr/><a:lstStyle><a:lvl1pPr marL="0" indent="0"><a:defRPr sz="1200"/></a:lvl1pPr>'
        '<a:lvl2pPr marL="457200"><a:defRPr sz="1000" i="1"/></a:lvl2pPr></a:lstStyle>'
        '<a:p><a:pPr algn="r"><a:lnSpc><a:spcPct val="150000"/></a:lnSpc>'
        '<a:spcBef><a:spcPts val="600"/></a:spcBef><a:spcAft><a:spcPct val="0"/></a:spcAft>'
        '</a:pPr><a:r><a:rPr lang="en-US"/><a:t>First</a:t></a:r><a:br><a:rPr lang="en-US"/></a:br>'
        '<a:r><a:rPr lang="en-US" baseline="30000"/><a:t>after a break</a:t></a:r></a:p>'
        '<a:p><a:pPr marL="457200" lvl="1" indent="-228600"><a:buFont typeface="Arial"/>'
        '<a:buChar char="&#8226;"/></a:pPr><a:r><a:rPr lang="en-US"><a:highlight>'
        '<a:srgbClr val="FFFF00"/></a:highlight></a:rPr><a:t>A bullet</a:t></a:r></a:p>'
        '<a:p><a:pPr marL="342900" indent="-342900"><a:buAutoNum type="arabicPeriod"/></a:pPr>'
        '<a:r><a:rPr lang="en-US"/><a:t>Numbered</a:t></a:r>'
        '<a:endParaRPr lang="en-US" sz="900"/></a:p>',
    ),
    (
        "linked",
        "$A$1",
        '<a:bodyPr/><a:lstStyle/><a:p><a:fld id="{8C2E1D3A-0B6C-4F2A-9E1D-3B5C7A9E0F12}" '
        'type="TxLink"><a:rPr lang="en-US" sz="1100"/><a:pPr/><a:t>linked value</a:t></a:fld>'
        '<a:endParaRPr lang="en-US" sz="1100"/></a:p>',
    ),
    (
        "theme font",
        "",
        '<a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" sz="1100">'
        '<a:solidFill><a:schemeClr val="tx1"><a:lumMod val="75000"/></a:schemeClr></a:solidFill>'
        '<a:latin typeface="+mn-lt"/></a:rPr><a:t>Theme font</a:t></a:r></a:p>',
    ),
    ("empty", "", '<a:bodyPr/><a:lstStyle/><a:p><a:endParaRPr lang="en-US" sz="1100"/></a:p>'),
]
"""The text boxes of the ``shape_text`` fixture, one rectangle per case, a row band each."""


def _text_drawing() -> bytes:
    """The ``shape_text`` fixture's drawing part."""
    anchors = []
    for k, (name, link, body) in enumerate(TEXT_CASES):
        row = 1 + 4 * k
        anchors.append(
            f"<xdr:twoCellAnchor><xdr:from><xdr:col>1</xdr:col><xdr:colOff>0</xdr:colOff>"
            f"<xdr:row>{row}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to>"
            f"<xdr:col>4</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>{row + 3}</xdr:row>"
            f'<xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:sp macro="" textlink="{link}">'
            f'<xdr:nvSpPr><xdr:cNvPr id="{k + 2}" name="{name}"/><xdr:cNvSpPr txBox="1"/>'
            f'</xdr:nvSpPr><xdr:spPr><a:xfrm><a:off x="609600" y="{190500 * row}"/>'
            f'<a:ext cx="1828800" cy="571500"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/>'
            f"</a:prstGeom><a:noFill/></xdr:spPr><xdr:txBody>{body}</xdr:txBody></xdr:sp>"
            f"<xdr:clientData/></xdr:twoCellAnchor>"
        )
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        f'<xdr:wsDr xmlns:xdr="{SHAPES_XDR}" xmlns:a="{SHAPES_A}" xmlns:r="{SHAPES_R}">'
        + "".join(anchors)
        + "</xdr:wsDr>"
    ).encode()


def shape_text(wb: xlsxwriter.Workbook) -> None:
    """Text boxes in each body, paragraph and run form, one linked to A1."""
    ws = wb.add_worksheet("Text")
    ws.write("A1", "linked value")
    ws.insert_textbox("B2", "replaced")


def _text_rewrite(data: bytes) -> bytes:
    """XlsxWriter's workbook with its drawing replaced by the text boxes' own."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            name = info.filename
            body = _text_drawing() if name == "xl/drawings/drawing1.xml" else src.read(info)
            dst.writestr(name, body, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()


CONTROL_CASES: list[tuple[str, str, str]] = [
    # (object type, the text box's markup, the client data after the anchor)
    (
        "Button",
        '<div style=\'text-align:center\'><font face="Calibri" size="220" color="#000000">'
        'Press </font><font face="Arial" size="280" color="#FF0000"><b>here</b></font></div>',
        "<x:PrintObject>False</x:PrintObject><x:AutoFill>False</x:AutoFill>"
        "<x:FmlaMacro>[0]!Clicked</x:FmlaMacro><x:TextHAlign>Center</x:TextHAlign>"
        "<x:TextVAlign>Center</x:TextVAlign>",
    ),
    (
        "Checkbox",
        '<div style=\'text-align:left\'><font face="Calibri" size="220" color="#000000">'
        "Checked</font></div>",
        "<x:AutoFill>False</x:AutoFill><x:AutoLine>False</x:AutoLine>"
        "<x:TextVAlign>Center</x:TextVAlign><x:FmlaLink>$A$1</x:FmlaLink>"
        "<x:Checked>1</x:Checked><x:NoThreeD/>",
    ),
    (
        "Radio",
        '<div style=\'text-align:left\'><font face="Calibri" size="220" color="#000000">'
        "Option</font></div>",
        "<x:AutoFill>False</x:AutoFill><x:AutoLine>False</x:AutoLine>"
        "<x:TextVAlign>Center</x:TextVAlign><x:FmlaLink>$A$2</x:FmlaLink>"
        "<x:Checked>1</x:Checked><x:FirstButton/>",
    ),
    (
        "Drop",
        "",
        "<x:AutoFill>False</x:AutoFill><x:AutoLine>False</x:AutoLine>"
        "<x:FmlaLink>$A$3</x:FmlaLink><x:FmlaRange>$D$1:$D$5</x:FmlaRange>"
        "<x:Sel>3</x:Sel><x:DropLines>4</x:DropLines><x:DropStyle>Combo</x:DropStyle>",
    ),
    (
        "List",
        "",
        "<x:AutoFill>False</x:AutoFill><x:AutoLine>False</x:AutoLine>"
        "<x:FmlaRange>$D$1:$D$5</x:FmlaRange><x:Sel>2</x:Sel><x:SelType>Single</x:SelType>",
    ),
    (
        "List",
        "",
        "<x:AutoFill>False</x:AutoFill><x:AutoLine>False</x:AutoLine>"
        "<x:FmlaRange>$D$1:$D$5</x:FmlaRange><x:SelType>Multi</x:SelType>",
    ),
    (
        "Spin",
        "",
        "<x:AutoFill>False</x:AutoFill><x:AutoLine>False</x:AutoLine>"
        "<x:FmlaLink>$A$4</x:FmlaLink><x:Val>5</x:Val><x:Min>0</x:Min><x:Max>10</x:Max>"
        "<x:Inc>1</x:Inc>",
    ),
    (
        "Scroll",
        "",
        "<x:AutoFill>False</x:AutoFill><x:AutoLine>False</x:AutoLine>"
        "<x:FmlaLink>$A$5</x:FmlaLink><x:Val>30</x:Val><x:Min>0</x:Min><x:Max>100</x:Max>"
        "<x:Inc>1</x:Inc><x:Page>10</x:Page><x:Horiz/><x:Dx>16</x:Dx>",
    ),
    (
        "GBox",
        '<div style=\'text-align:left\'><font face="Calibri" size="220" color="#000000">'
        "Group</font></div>",
        "<x:AutoFill>False</x:AutoFill><x:AutoLine>False</x:AutoLine><x:NoThreeD/>",
    ),
    (
        "Label",
        '<div style=\'text-align:left\'><font face="Calibri" size="220" color="#000000">'
        "A label</font></div>",
        "<x:AutoFill>False</x:AutoFill><x:AutoLine>False</x:AutoLine>",
    ),
]
"""The form controls of the ``controls`` fixture, one per row band, written as VML only (as
Excel 2007 wrote them) for Excel to add their ``ctrlProps`` parts and ``<controls>`` entries."""


def _controls_vml() -> bytes:
    """The ``controls`` fixture's VML drawing."""
    shapes = []
    for k, (kind, text, client) in enumerate(CONTROL_CASES):
        row = 1 + 3 * k
        box = (
            f"<v:textbox style='mso-direction-alt:auto' o:singleclick=\"f\">{text}</v:textbox>"
            if text
            else ""
        )
        shapes.append(
            f'<v:shape id="_x0000_s{1025 + k}" type="#_x0000_t201" style=\'position:absolute;'
            f"margin-left:120pt;margin-top:{15 * row}pt;width:90pt;height:30pt;z-index:{k + 1}'"
            f' filled="f" stroked="f" o:insetmode="auto"><o:lock v:ext="edit" rotation="t"/>'
            f'{box}<x:ClientData ObjectType="{kind}"><x:Anchor>2, 0, {row}, 0, 4, 0, '
            f"{row + 2}, 0</x:Anchor>{client}</x:ClientData></v:shape>"
        )
    return (
        '<xml xmlns:v="urn:schemas-microsoft-com:vml" xmlns:o="urn:schemas-microsoft-com:office:'
        'office" xmlns:x="urn:schemas-microsoft-com:office:excel"><o:shapelayout v:ext="edit">'
        '<o:idmap v:ext="edit" data="1"/></o:shapelayout><v:shapetype id="_x0000_t201" '
        'coordsize="21600,21600" o:spt="201" path="m,l,21600r21600,l21600,xe"><v:stroke '
        'joinstyle="miter"/><v:path shadowok="f" o:extrusionok="f" strokeok="f" fillok="f" '
        'o:connecttype="rect"/><o:lock v:ext="edit" shapetype="t"/></v:shapetype>'
        + "".join(shapes)
        + "</xml>"
    ).encode()


def controls(wb: xlsxwriter.Workbook) -> None:
    """Form controls of each kind (:data:`CONTROL_CASES`), their links in A, their list in D."""
    ws = wb.add_worksheet("Controls")
    ws.write_column("A1", [True, 1, 3, 5, 30])
    ws.write_column("D1", ["one", "two", "three", "four", "five"])
    ws.insert_button("C2", {"caption": "replaced"})


def _controls_rewrite(data: bytes) -> bytes:
    """XlsxWriter's workbook with its VML replaced by the controls' own."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            name = info.filename
            body = _controls_vml() if name.endswith(".vml") else src.read(info)
            dst.writestr(name, body, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()


STYLED_BASES: dict[str, tuple[str, str, frozenset[str]]] = {
    "slicer_style": ("pivot_slicers/all.before.xlsx", "xl/slicers/slicer1.xml",
                     frozenset({"dxfs", "table", "slicer", "timeline", "set"})),
    "timeline_style": ("pivot_grouped_slicers/group_timeline.0.xlsx", "xl/timelines/timeline1.xml",
                       frozenset({"dxfs", "table", "slicer", "timeline", "set"})),
    "style_dxfs": ("pivot_slicers/all.before.xlsx", "xl/slicers/slicer1.xml",
                   frozenset({"dxfs"})),
    "style_table": ("pivot_slicers/all.before.xlsx", "xl/slicers/slicer1.xml",
                    frozenset({"table"})),
    "style_slicer": ("pivot_slicers/all.before.xlsx", "xl/slicers/slicer1.xml",
                     frozenset({"dxfs", "table", "slicer"})),
    "style_slicer_set": ("pivot_slicers/all.before.xlsx", "xl/slicers/slicer1.xml",
                         frozenset({"dxfs", "table", "slicer", "set"})),
    "style_timeline": ("pivot_grouped_slicers/group_timeline.0.xlsx", "xl/timelines/timeline1.xml",
                       frozenset({"dxfs", "table", "timeline", "set"})),
    "style_timeline_own": ("pivot_grouped_slicers/group_timeline.0.xlsx",
                           "xl/timelines/timeline1.xml",
                           frozenset({"dxfs", "table", "timeline", "set", "own"})),
    "style_timeline_bare": ("pivot_grouped_slicers/group_timeline.0.xlsx",
                            "xl/timelines/timeline1.xml",
                            frozenset({"dxfs", "timeline", "set", "own", "bare"})),
    "style_timeline_main": ("pivot_grouped_slicers/group_timeline.0.xlsx",
                            "xl/timelines/timeline1.xml",
                            frozenset({"dxfs", "table", "timeline", "set", "own", "main"})),
}  # fmt: skip
"""Excel-saved workbooks with a slicer or a timeline, given a custom style for Excel to save."""
_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_X15 = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/main"
_STYLE_DXFS = (
    '<dxfs count="1"><dxf><font><b/></font></dxf></dxfs>'
    '<tableStyles count="1" defaultTableStyle="TableStyleMedium2" '
    'defaultPivotStyle="PivotStyleLight16"><tableStyle name="Mine" pivot="0" table="0" '
    'count="1"><tableStyleElement type="wholeTable" dxfId="0"/></tableStyle></tableStyles>'
)
_EXT_DXFS = (
    f'<ext uri="{{46F421CA-312F-682f-3DD2-61675219B42D}}" xmlns:x14="{_X14}">'
    '<x14:dxfs count="2"><dxf><fill><patternFill><bgColor rgb="FFFF0000"/></patternFill></fill>'
    "</dxf><dxf><font><i/></font></dxf></x14:dxfs></ext>"
)
_SLICER_STYLES = (
    '<x14:slicerStyles defaultSlicerStyle="SlicerStyleLight1"><x14:slicerStyle name="Mine">'
    '<x14:slicerStyleElements><x14:slicerStyleElement type="selectedItemWithData" dxfId="0"/>'
    '<x14:slicerStyleElement type="unselectedItemWithData" dxfId="1"/>'
    "</x14:slicerStyleElements></x14:slicerStyle></x14:slicerStyles>"
)
_TIMELINE_STYLES = (
    '<x15:timelineStyles defaultTimelineStyle="TimeSlicerStyleLight1"><x15:timelineStyle '
    'name="Mine"><x15:timelineStyleElements><x15:timelineStyleElement type="selectionLabel" '
    'dxfId="0"/><x15:timelineStyleElement type="timeLevel" dxfId="1"/>'
    "</x15:timelineStyleElements></x15:timelineStyle></x15:timelineStyles>"
)


def _styled(name: str) -> Callable[[bytes], bytes]:
    """A rewrite giving a committed workbook's slicer or timeline the custom style ``Mine``."""
    base, part, pieces = STYLED_BASES[name]

    def rewrite(_: bytes) -> bytes:
        data = (ROOT / "tests" / "files" / base).read_bytes()
        out = io.BytesIO()
        with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
            for info in src.infolist():
                body = src.read(info)
                if info.filename == "xl/styles.xml":
                    text = body.decode()
                    if "table" in pieces:
                        text = re.sub(r'<dxfs count="0"/>', _STYLE_DXFS, text, count=1)
                        text = re.sub(r'<tableStyles count="0"[^>]*/>', "", text, count=1)
                    if "dxfs" in pieces:
                        text = text.replace("<extLst>", "<extLst>" + _EXT_DXFS, 1)
                    if "slicer" in pieces:
                        text = re.sub(r"<x14:slicerStyles [^>]*/>", _SLICER_STYLES, text, count=1)
                    if "timeline" in pieces:
                        styles = _TIMELINE_STYLES
                        if "own" in pieces:  # its own name, and its own whole-table style
                            styles = styles.replace('name="Mine"', 'name="Line"')
                            line = (
                                '<tableStyle name="Line" pivot="0" table="0" count="1">'
                                '<tableStyleElement type="wholeTable" dxfId="0"/></tableStyle>'
                            )
                            if "bare" in pieces:
                                text = re.sub(
                                    r'<dxfs count="0"/>',
                                    _STYLE_DXFS[: _STYLE_DXFS.index("<tableStyles")],
                                    text,
                                    count=1,
                                )
                            else:
                                text = text.replace("</tableStyles>", line + "</tableStyles>", 1)
                                text = text.replace(
                                    '<tableStyles count="1"', '<tableStyles count="2"'
                                )
                        if "main" in pieces:  # an index only the main list holds
                            styles = styles.replace('dxfId="0"', 'dxfId="2"')
                            text = text.replace(
                                '<dxfs count="1"><dxf><font><b/></font></dxf></dxfs>',
                                '<dxfs count="3"><dxf><font><b/></font></dxf><dxf><font><u/>'
                                "</font></dxf><dxf><font><strike/></font></dxf></dxfs>",
                                1,
                            )
                        text = re.sub(r"<x15:timelineStyles [^>]*/>", styles, text, count=1)
                    body = text.encode()
                elif info.filename == part and "set" in pieces:
                    style = b"Line" if "own" in pieces else b"Mine"
                    body = re.sub(
                        rb"<(slicer|timeline) name=", rb'<\1 style="' + style + b'" name=', body
                    )
                dst.writestr(info, body, compress_type=zipfile.ZIP_DEFLATED)
        return out.getvalue()

    return rewrite


def styled_base(wb: xlsxwriter.Workbook) -> None:
    """A placeholder sheet: the workbook is a committed one (:data:`STYLED_BASES`), rewritten."""
    wb.add_worksheet("Unused")


FIXTURES: dict[str, Callable[[xlsxwriter.Workbook], None]] = {
    "tables": tables,
    "conditional": conditional,
    "drawings": drawings,
    "notes": notes,
    "preserve": preserve,
    "links": links,
    "shapes": shapes,
    "shape_text": shape_text,
    "controls": controls,
    "slicer_style": styled_base,
    "timeline_style": styled_base,
    **dict.fromkeys((n for n in STYLED_BASES if n.startswith("style_")), styled_base),
}
REWRITES: dict[str, Callable[[bytes], bytes]] = {
    "shapes": _shapes_rewrite,
    "shape_text": _text_rewrite,
    "controls": _controls_rewrite,
    "slicer_style": _styled("slicer_style"),
    "timeline_style": _styled("timeline_style"),
    **{n: _styled(n) for n in STYLED_BASES if n.startswith("style_")},
}
"""Changes made to a fixture's package after XlsxWriter writes it, before Excel opens it."""


def strip(data: bytes) -> bytes:
    """Excel's copy without ``x15ac:absPath`` and ``cp:lastModifiedBy``; stops if a path is left.

    Every other account it names is recorded as anonymous (``capture/identity.py``), and a printer's
    name is blank in its settings.
    """
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        binary = "xl/workbook.bin" in src.namelist()
        for info in src.infolist():
            body = src.read(info)
            if binary and binary_parts.holds_records(info.filename):
                body = binary_parts.cleaned(info.filename, body)
            if binary_parts.printer_settings(info.filename):
                body = binary_parts.without_device(body)
            body = re.sub(rb"<x15ac:absPath\b[^>]*/>", b"", body)
            body = re.sub(rb"<cp:lastModifiedBy>[^<]*</cp:lastModifiedBy>", b"", body)
            body = re.sub(rb"<cp:lastModifiedBy\s*/>", b"", body)
            texts = [("", body)]
            if body.startswith(vba.SIGNATURE):  # a VBA project's text is compressed
                texts += vba.texts(body)
            texts += [("(UTF-16)", text) for text in binary_parts.narrowed(body)]
            for stream, text in texts:
                if HOME_PATH.search(text):
                    raise SystemExit(f"{info.filename} {stream}: a home-directory path is left")
                if LOGIN is not None and LOGIN.search(text):
                    raise SystemExit(f"{info.filename} {stream}: the login name is left")
            dst.writestr(info, body, compress_type=zipfile.ZIP_DEFLATED)
    return anonymous_package(out.getvalue())


SVG = (
    b'<svg xmlns="http://www.w3.org/2000/svg" width="96" height="96" viewBox="0 0 96 96">'
    b'<rect x="8" y="8" width="80" height="80" fill="#3C8C5A"/>'
    b'<circle cx="48" cy="48" r="24" fill="#F0F0F0"/></svg>'
)
"""A picture drawn here, to stand in for any SVG a hand-made workbook holds (an icon)."""
DESCRIPTION = b"A square drawn for the tests"
DESCR = re.compile(rb'(<xdr:cNvPr\b[^>]*?)\bdescr="[^"]*"')
GRAPHIC = re.compile(rb'(<xdr:cNvPr\b[^>]*?)\bname="Graphic (\d+)"')


def anonymous(data: bytes, replace: list[str]) -> bytes:
    """People renamed, the creator dropped, pictures replaced with ones drawn here.

    Every SVG part becomes :data:`SVG` and every named PNG a solid one of the same size (a
    picture could identify someone or be another's artwork, such as an icon and its PNG
    fallback); the drawings' picture names and descriptions say what the picture now is.
    """
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename.startswith("xl/persons/"):
                body = re.sub(rb'displayName="[^"]*"', b'displayName="Writer"', body)
                body = re.sub(rb'userId="[^"]*"', b'userId="Writer"', body)
                body = re.sub(rb'providerId="[^"]*"', b'providerId="None"', body)
            body = re.sub(rb"<dc:creator>[^<]*</dc:creator>", b"", body)
            if info.filename in replace:
                width, height = struct.unpack(">II", body[16:24])
                body = png(width, height, (120, 160, 90))
            if info.filename.endswith(".svg"):
                body = SVG
            if re.match(r"xl/drawings/drawing\d+\.xml$", info.filename):
                body = DESCR.sub(rb'\1descr="' + DESCRIPTION + b'"', body)
                body = GRAPHIC.sub(rb'\1name="Picture \2"', body)
            dst.writestr(info, body, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()


def adopt(source: Path, name: str, replace: list[str]) -> None:
    """Strip and write a hand-made workbook (``.xlsx`` or ``.xlsm``) without opening it in Excel.

    It is taken from Excel's own documents folder, the capture folder inside it, or the Downloads
    folder, where a workbook made in Excel for Windows is copied to the Mac.
    """
    if source.parent == Path():
        source = CONTAINER.parent / source
    folders = (CONTAINER, CONTAINER.parent, DOWNLOADS)
    if source.parent.resolve() not in {f.resolve() for f in folders}:
        raise SystemExit(f"only a workbook in {', '.join(map(str, folders))} is adopted")
    if source.suffix.lower() not in (".xlsx", ".xlsm"):
        raise SystemExit(f"only an .xlsx or .xlsm workbook is adopted: {source.name}")
    target = OUTPUT / f"{name}{source.suffix.lower()}"
    OUTPUT.mkdir(parents=True, exist_ok=True)
    target.write_bytes(strip(anonymous(source.read_bytes(), replace)))
    print(f"{source.name}: wrote {target.relative_to(ROOT)}")


def main(names: list[str]) -> None:
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    OUTPUT.mkdir(parents=True, exist_ok=True)
    for name in names or list(FIXTURES):
        src, copy = CONTAINER / f"xlio_fixture_{name}.xlsx", CONTAINER / f"xlio_{name}.xlsx"
        try:
            import xlsxwriter

            wb = xlsxwriter.Workbook(str(src))
            FIXTURES[name](wb)
            wb.close()
            if name in REWRITES:
                src.write_bytes(REWRITES[name](src.read_bytes()))
            copy.unlink(missing_ok=True)
            error = save_copy(src, copy)
            if error:
                print(f"{name}: Excel refused it ({error})")
                continue
            target = OUTPUT / f"{name}.xlsx"
            target.write_bytes(strip(copy.read_bytes()))
            print(f"{name}: wrote {target.relative_to(ROOT)}")
        finally:
            src.unlink(missing_ok=True)
            copy.unlink(missing_ok=True)


def rework(name: str, replace: list[str]) -> None:
    """Apply the adopting steps again to a committed hand-made workbook, in place."""
    target = OUTPUT / f"{name}.xlsx"
    target.write_bytes(strip(anonymous(target.read_bytes(), replace)))
    print(f"reworked {target.relative_to(ROOT)}")


if __name__ == "__main__":
    cli.main(__doc__, {
        "save": (main, ["name..."], "have Excel save the named fixtures (all when none)"),
        "adopt": (lambda f, n, m: adopt(Path(f), n, m), ["file", "name", "media..."],
                  "adopt a workbook made by hand in Excel"),
        "rework": (rework, ["name", "media..."], "rework an adopted fixture"),
    })  # fmt: skip
