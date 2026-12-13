"""Form controls: ``<controls>``, ``ctrlProps`` and the VML copy's text and client data.

``preserve.xlsx`` holds a button Excel 16 for Mac saved (``capture/fixtures.py``).
"""

from __future__ import annotations

import time
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from tests.watchdog import bounded
from xlio._controls import client_fields, read_controls, read_form_control, vml_text
from xlio._drawing import Marker

PRESERVE = Path(__file__).parent / "files" / "excel" / "preserve.xlsx"
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"


def part(name: str) -> bytes:
    with zipfile.ZipFile(PRESERVE) as z:
        return z.read(name)


def test_the_saved_button():
    sheet = ET.fromstring(part("xl/worksheets/sheet1.xml"))
    controls = next(e for e in sheet.iter() if e.tag == f"{{{MAIN}}}controls")
    (button,) = read_controls(controls, {"rId3": "xl/ctrlProps/ctrlProp1.xml"})
    assert (button.shape_id, button.name, button.part) == (
        1025,
        "Button 1",
        "xl/ctrlProps/ctrlProp1.xml",
    )
    assert (button.macro, button.print, button.move_with_cells, button.size_with_cells) == (
        "[0]!Button1_Click", False, True, True,
    )  # fmt: skip
    assert button.anchor is not None
    assert (button.anchor.from_, button.anchor.to) == (
        Marker(6, 0, 1, 0), Marker(7, 203200, 2, 127000),
    )  # fmt: skip
    props = read_form_control(ET.fromstring(part("xl/ctrlProps/ctrlProp1.xml")), "p")
    assert (props.object_type, props.lock_text, props.checked) == ("Button", True, None)


def test_the_saved_buttons_vml_text_and_fields():
    vml = part("xl/drawings/vmlDrawing1.vml")
    (run,) = vml_text(vml)
    assert (run.text, run.face, run.size, run.color, run.bold) == (
        "Press", "Calibri", 11.0, "#000000", False,
    )  # fmt: skip
    assert client_fields(vml) == (
        ("Anchor", "6, 0, 1, 0, 7, 16, 2, 10"), ("PrintObject", "False"),
        ("AutoFill", "False"), ("FmlaMacro", "[0]!Button1_Click"),
        ("TextHAlign", "Center"), ("TextVAlign", "Center"),
    )  # fmt: skip


def test_runs_in_fonts_and_paragraphs():
    body = (
        b'<v:textbox><div style=\'text-align:center\'><font face="Calibri" size="220">Press '
        b'</font><font face="Arial" size="280" color="#FF0000"><b>here</b></font></div>'
        b'<div><font size="200"><i>next &amp; last</i></font></div></v:textbox>'
    )
    runs = vml_text(body)
    assert [(r.text, r.paragraph, r.face, r.size, r.bold, r.italic) for r in runs] == [
        ("Press ", 0, "Calibri", 11.0, False, False),
        ("here", 0, "Arial", 14.0, True, False),
        ("next & last", 1, None, 10.0, False, True),
    ]


def test_repeated_client_fields_are_kept_in_order():
    body = (
        b'<x:ClientData ObjectType="List"><x:SelType>Multi</x:SelType><x:Sel>1</x:Sel>'
        b"<x:Sel>3</x:Sel><x:NoThreeD/></x:ClientData>"
    )
    assert client_fields(body) == (
        ("SelType", "Multi"),
        ("Sel", "1"),
        ("Sel", "3"),
        ("NoThreeD", ""),
    )
    assert client_fields(b'<x:ClientData ObjectType="Note"/>') == ()


def test_form_control_properties_and_items():
    root = ET.fromstring(
        f'<formControlPr xmlns="{X14}" objectType="List" selType="multi" multiSel="1,3" '
        'fmlaRange="$D$1:$D$5" sel="2" noThreeD="1" val="x"><itemLst><item val="a"/>'
        '<item val="b"/></itemLst></formControlPr>'
    )
    props = read_form_control(root, "xl/ctrlProps/ctrlProp2.xml")
    assert (props.object_type, props.sel_type, props.multi_sel, props.sel) == (
        "List",
        "multi",
        "1,3",
        2,
    )
    assert (props.fmla_range, props.no_three_d, props.val, props.items) == (
        "$D$1:$D$5", True, None, ("a", "b"),
    )  # fmt: skip


def test_a_control_outside_alternate_content_and_a_missing_part():
    controls = ET.fromstring(
        f'<controls xmlns="{MAIN}" xmlns:r="http://schemas.openxmlformats.org/officeDocument/'
        '2006/relationships"><control shapeId="1026" r:id="rId9" name="Check Box 2"/></controls>'
    )
    (control,) = read_controls(controls, {})
    assert (control.shape_id, control.relationship_id, control.part, control.anchor) == (
        1026, "rId9", None, None,
    )  # fmt: skip


@bounded(seconds=60)
def test_crafted_vml_text_is_read_in_linear_time():
    nested = b"<font size='200'>" * 200_000 + b"x" + b"</font>" * 200_000
    many = b"<div><b>y</b></div>" * 200_000
    start = time.perf_counter()
    assert len(vml_text(b"<v:textbox>" + nested + b"</v:textbox>")) == 1
    assert len(vml_text(b"<v:textbox>" + many + b"</v:textbox>")) == 200_000
    unclosed = b"<x:ClientData>" + b"<x:Sel>1" * 200_000 + b"</x:ClientData>"
    assert len(client_fields(unclosed)) == 200_000
    assert time.perf_counter() - start < 20
