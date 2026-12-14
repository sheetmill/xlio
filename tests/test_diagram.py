"""SmartArt: a diagram frame's parts and the drawing saved beside its data.

Crafted after the structure Excel writes (the frame's ``dgm:relIds`` and the data model's
``dsp:dataModelExt`` both resolved by the sheet drawing part's relationships); no workbook Excel
saved with a diagram is committed yet.
"""

from __future__ import annotations

import io
import xml.etree.ElementTree as ET

import xlio
from tests.test_controls import PRESERVE
from tests.test_drawing import SHEET_RELS, XDR, A, drawing_xml, marker, rels, sheet_with, two_cell
from tests.watchdog import bounded
from xlio._diagram import diagram_ids

DGM = "http://schemas.openxmlformats.org/drawingml/2006/diagram"
DSP = "http://schemas.microsoft.com/office/drawing/2008/diagram"
R07 = "http://schemas.microsoft.com/office/2007/relationships"
DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"

FRAME = (
    '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="2" name="Diagram 1"/>'
    '<xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/>'
    '<a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="' + DGM + '">'
    f'<dgm:relIds xmlns:dgm="{DGM}" r:dm="rId1" r:lo="rId2" r:qs="rId3" r:cs="rId4"/>'
    "</a:graphicData></a:graphic></xdr:graphicFrame>"
)
DRAWING_RELS = rels(
    ("rId1", f"{DOC}/diagramData", "../diagrams/data1.xml"),
    ("rId2", f"{DOC}/diagramLayout", "../diagrams/layout1.xml"),
    ("rId3", f"{DOC}/diagramQuickStyle", "../diagrams/quickStyle1.xml"),
    ("rId4", f"{DOC}/diagramColors", "../diagrams/colors1.xml"),
    ("rId5", f"{R07}/diagramDrawing", "../diagrams/drawing1.xml"),
)
DATA = (
    f'<dgm:dataModel xmlns:dgm="{DGM}" xmlns:a="{A}"><dgm:ptLst/><dgm:extLst>'
    f'<a:ext uri="{DSP}"><dsp:dataModelExt xmlns:dsp="{DSP}" relId="rId5" minVer="{DGM}"/>'
    "</a:ext></dgm:extLst></dgm:dataModel>"
)


def sp(id_: int, name: str, box: tuple[int, int, int, int], text: str, rot: str = "") -> str:
    x, y, cx, cy = box
    return (
        f'<dsp:sp modelId="{{0000000{id_}-0000-0000-0000-000000000000}}"><dsp:nvSpPr>'
        f'<dsp:cNvPr id="{id_}" name="{name}"/><dsp:cNvSpPr/></dsp:nvSpPr><dsp:spPr>'
        f'<a:xfrm{rot}><a:off x="{x}" y="{y}"/><a:ext cx="{cx}" cy="{cy}"/></a:xfrm>'
        '<a:prstGeom prst="roundRect"><a:avLst/></a:prstGeom><a:solidFill><a:schemeClr '
        'val="accent1"/></a:solidFill></dsp:spPr><dsp:style><a:lnRef idx="2"><a:scrgbClr '
        'r="0" g="0" b="0"/></a:lnRef><a:fillRef idx="1"><a:scrgbClr r="0" g="0" b="0"/>'
        '</a:fillRef><a:effectRef idx="0"><a:scrgbClr r="0" g="0" b="0"/></a:effectRef>'
        '<a:fontRef idx="minor"><a:schemeClr val="lt1"/></a:fontRef></dsp:style>'
        '<dsp:txBody><a:bodyPr anchor="ctr"/><a:lstStyle/><a:p><a:r><a:rPr lang="en-US" '
        f'sz="2400"/><a:t>{text}</a:t></a:r></a:p></dsp:txBody><dsp:txXfrm>'
        f'<a:off x="{x + 10}" y="{y + 10}"/><a:ext cx="{cx - 20}" cy="{cy - 20}"/></dsp:txXfrm>'
        "</dsp:sp>"
    )


SAVED = (
    f'<dsp:drawing xmlns:dsp="{DSP}" xmlns:dgm="{DGM}" xmlns:a="{A}"><dsp:spTree>'
    '<dsp:nvGrpSpPr><dsp:cNvPr id="0" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr><dsp:grpSpPr/>'
    + sp(4, "", (0, 0, 1_000_000, 600_000), "First")
    + '<dsp:grpSp><dsp:nvGrpSpPr><dsp:cNvPr id="9" name=""/><dsp:cNvGrpSpPr/></dsp:nvGrpSpPr>'
    "<dsp:grpSpPr/>"
    + sp(5, "", (1_200_000, 0, 1_000_000, 600_000), "Second", ' rot="5400000" flipH="1"')
    + "</dsp:grpSp></dsp:spTree></dsp:drawing>"
)


def book(**parts: str) -> xlio.Workbook:
    base = {
        "xl/drawings/drawing1.xml": drawing_xml(
            two_cell(marker(1, 0, 1, 0), marker(6, 0, 12, 0), FRAME)
        ),
        "xl/drawings/_rels/drawing1.xml.rels": DRAWING_RELS,
        "xl/diagrams/data1.xml": DATA,
        "xl/diagrams/layout1.xml": f'<dgm:layoutDef xmlns:dgm="{DGM}"/>',
        "xl/diagrams/quickStyle1.xml": f'<dgm:styleDef xmlns:dgm="{DGM}"/>',
        "xl/diagrams/colors1.xml": f'<dgm:colorsDef xmlns:dgm="{DGM}"/>',
        "xl/diagrams/drawing1.xml": SAVED,
    }
    base.update(parts)
    data = sheet_with('<drawing r:id="rId1"/>', SHEET_RELS, **{k: v for k, v in base.items() if v})
    return xlio.open(io.BytesIO(data))


def diagram_of(workbook: xlio.Workbook) -> xlio.Diagram:
    sheet = workbook["Data"]
    assert sheet.drawing is not None
    (frame,) = sheet.drawing.objects
    assert (frame.kind, frame.name) == ("graphicFrame", "Diagram 1")
    assert frame.diagram is not None
    return frame.diagram


def test_a_diagram_and_its_saved_drawing():
    diagram = diagram_of(book())
    assert (diagram.data_part, diagram.layout_part, diagram.style_part, diagram.colors_part) == (
        "xl/diagrams/data1.xml", "xl/diagrams/layout1.xml",
        "xl/diagrams/quickStyle1.xml", "xl/diagrams/colors1.xml",
    )  # fmt: skip
    assert diagram.drawing_part == "xl/diagrams/drawing1.xml"
    assert diagram.missing == ()
    first, second = diagram.shapes  # the group's member in its place
    assert (first.id, first.box, first.text_box) == (
        4, (0, 0, 1_000_000, 600_000), (10, 10, 999_980, 599_980),
    )  # fmt: skip
    assert (second.box[0], second.rotation, second.flip_h) == (1_200_000, 90.0, True)
    assert first.shape is not None
    assert first.shape.geometry == "roundRect"
    assert first.shape.text is not None
    assert first.shape.text.paragraphs[0].runs[0].text == "First"
    assert first.shape.style is not None
    assert first.shape.style.font is not None
    assert first.shape.style.font.index == "minor"


def test_a_missing_saved_drawing_is_listed_not_refused():
    diagram = diagram_of(book(**{"xl/diagrams/drawing1.xml": ""}))
    assert (diagram.drawing_part, diagram.shapes) == (None, ())
    assert diagram.missing == ("drawing",)


def test_a_data_model_without_its_extension():
    data = f'<dgm:dataModel xmlns:dgm="{DGM}"><dgm:ptLst/></dgm:dataModel>'
    diagram = diagram_of(book(**{"xl/diagrams/data1.xml": data}))
    assert (diagram.drawing_part, diagram.missing) == (None, ())  # none named


def test_missing_parts_and_relationships():
    no_rels = rels(("rId1", f"{DOC}/diagramData", "../diagrams/data1.xml"))
    diagram = diagram_of(book(**{"xl/drawings/_rels/drawing1.xml.rels": no_rels}))
    assert diagram.layout_part is None
    assert diagram.missing == ("layout", "style", "colors", "drawing")
    gone = diagram_of(book(**{"xl/diagrams/data1.xml": ""}))
    assert (gone.data_part, gone.drawing_part) == (None, None)
    assert gone.missing == ("data",)


def test_a_frame_that_is_not_a_diagram():
    chart = ET.fromstring(
        f'<xdr:graphicFrame xmlns:xdr="{XDR}" xmlns:a="{A}"><a:graphic>'
        '<a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"/>'
        "</a:graphic></xdr:graphicFrame>"
    )
    assert diagram_ids(chart) is None


def test_a_drawing_without_diagrams_has_none():
    drawing = xlio.open(PRESERVE)["Data"].drawing
    assert drawing is None or all(o.diagram is None for o in drawing.objects)


def grouped(depth: int) -> str:
    group = (
        '<xdr:grpSp><xdr:nvGrpSpPr><xdr:cNvPr id="1" name="g"/><xdr:cNvGrpSpPr/>'
        "</xdr:nvGrpSpPr><xdr:grpSpPr/>"
    )
    return group * depth + FRAME + "</xdr:grpSp>" * depth


def test_a_diagram_inside_a_group():
    anchor = two_cell(marker(1, 0, 1, 0), marker(6, 0, 12, 0), grouped(2))
    sheet = book(**{"xl/drawings/drawing1.xml": drawing_xml(anchor)})["Data"]
    (group,) = sheet.drawing.objects
    (inner,) = group.children
    (frame,) = inner.children
    assert frame.diagram is not None
    assert len(frame.diagram.shapes) == 2


@bounded(seconds=60)
def test_a_diagram_deep_in_nested_groups_costs_linear_time():
    anchor = two_cell(marker(1, 0, 1, 0), marker(6, 0, 12, 0), grouped(1_500))
    sheet = book(**{"xl/drawings/drawing1.xml": drawing_xml(anchor)})["Data"]
    obj = sheet.drawing.objects[0]
    depth = 0
    while obj.children:
        obj, depth = obj.children[0], depth + 1
    assert depth == 1_500
    assert obj.diagram is not None
