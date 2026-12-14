"""Form controls: ``<controls>``, ``ctrlProps`` and the VML copy's text and client fields.

``preserve.xlsx`` holds a button Excel 16 for Mac saved (``capture/fixtures.py``).
"""

from __future__ import annotations

import io
import time
import xml.etree.ElementTree as ET
from pathlib import Path

import xlio
from tests.test_drawing import rels, sheet_with, vml_package
from tests.test_read import DOC
from tests.watchdog import bounded
from xlio import Marker
from xlio._controls import read_controls, read_form_control
from xlio._drawing import _client_fields, _vml_text

PRESERVE = Path(__file__).parent / "files" / "excel" / "preserve.xlsx"
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
R = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def test_the_saved_button():
    sheet = xlio.open(PRESERVE)["Data"]
    (button,) = sheet.controls
    assert (button.shape_id, button.name, button.relationship_id, button.part) == (
        1025, "Button 1", "rId3", "xl/ctrlProps/ctrlProp1.xml",
    )  # fmt: skip
    assert (button.macro, button.print, button.move_with_cells, button.size_with_cells) == (
        "[0]!Button1_Click", False, True, True,
    )  # fmt: skip
    assert button.anchor is not None
    assert (button.anchor.from_, button.anchor.to) == (
        Marker(6, 0, 1, 0), Marker(7, 203200, 2, 127000),
    )  # fmt: skip
    assert button.properties is not None
    assert (button.properties.object_type, button.properties.lock_text) == ("Button", True)
    assert button.properties.checked is None
    assert not [u for u in sheet.unparsed if u.path == "worksheet/AlternateContent"]


def test_the_saved_buttons_vml_copy():
    vml = xlio.open(PRESERVE)["Data"].legacy_drawing
    assert vml is not None
    (shape,) = vml.shapes
    assert shape.id == "_x0000_s1025"
    (run,) = shape.text
    assert (run.text, run.face, run.size, run.color, run.bold, run.paragraph) == (
        "Press", "Calibri", 11.0, "#000000", False, 0,
    )  # fmt: skip
    assert [name for name, _ in shape.client_fields] == [
        "Anchor", "PrintObject", "AutoFill", "FmlaMacro", "TextHAlign", "TextVAlign",
    ]  # fmt: skip
    assert dict(shape.client_fields)["FmlaMacro"] == "[0]!Button1_Click"
    anchor = shape.client_fields[0][1]  # as stored, with its line break and indent
    assert anchor.split() == ["6,", "0,", "1,", "0,", "7,", "16,", "2,", "10"]


def test_runs_in_fonts_and_paragraphs():
    body = (
        b'<v:textbox><div style=\'text-align:center\'><font face="Calibri" size="220">Press '
        b'</font><font face="Arial" size="280" color="#FF0000"><b>here</b></font></div>'
        b'<div><font size="200"><i>next &amp; last</i></font></div></v:textbox>'
    )
    runs = _vml_text(body)
    assert [(r.text, r.paragraph, r.face, r.size, r.bold, r.italic) for r in runs] == [
        ("Press ", 0, "Calibri", 11.0, False, False),
        ("here", 0, "Arial", 14.0, True, False),
        ("next & last", 1, None, 10.0, False, True),
    ]


def test_repeated_client_fields_are_kept_in_order():
    data = (
        b'<xml><v:shape id="_x0000_s1030"><x:ClientData ObjectType="List">'
        b"<x:SelType>Multi</x:SelType><x:Sel>1</x:Sel><x:Sel>3</x:Sel><x:NoThreeD/>"
        b"</x:ClientData></v:shape></xml>"
    )
    vml = xlio.open(io.BytesIO(vml_package(data)))["Data"].legacy_drawing
    (shape,) = vml.shapes
    assert shape.client_fields == (
        ("SelType", "Multi"), ("Sel", "1"), ("Sel", "3"), ("NoThreeD", ""),
    )  # fmt: skip
    assert shape.client_data["Sel"] == "1"  # the first of a name
    assert _client_fields(b'<x:ClientData ObjectType="Note"/>') == ()


def test_form_control_properties_and_items():
    root = ET.fromstring(
        f'<formControlPr xmlns="{X14}" objectType="Scroll" horiz="1" val="x" dx="16" '
        'selType="multi" multiSel="1,3" fmlaRange="$D$1:$D$5" sel="2" noThreeD="1">'
        '<itemLst><item val="a"/><item val="b"/></itemLst></formControlPr>'
    )
    props = read_form_control(root, "xl/ctrlProps/ctrlProp2.xml")
    assert (props.object_type, props.horiz, props.val, props.dx) == ("Scroll", True, None, 16)
    assert (props.sel_type, props.multi_sel, props.sel) == ("multi", "1,3", 2)
    assert (props.fmla_range, props.no_three_d, props.item_lst) == ("$D$1:$D$5", True, ("a", "b"))


def test_a_control_outside_alternate_content_with_a_missing_part():
    controls = ET.fromstring(
        f'<controls xmlns="{MAIN}" xmlns:r="{R}">'
        '<control shapeId="1026" r:id="rId9" name="Check Box 2"/></controls>'
    )
    (control,) = read_controls(controls, {}, lambda part: None)
    assert (control.shape_id, control.relationship_id, control.part) == (1026, "rId9", None)
    assert (control.properties, control.anchor) == (None, None)


def test_controls_read_from_a_sheet_with_the_fallback_only():
    sheet = (
        '<mc:AlternateContent xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/'
        '2006"><mc:Fallback><controls><control shapeId="1027" r:id="rId3" name="Spin"/>'
        "</controls></mc:Fallback></mc:AlternateContent>"
    )
    props = f'<formControlPr xmlns="{X14}" objectType="Spin" val="5" min="0" max="10"/>'
    data = sheet_with(
        sheet,
        rels(("rId3", f"{DOC}/ctrlProp", "../ctrlProps/ctrlProp1.xml")),
        **{"xl/ctrlProps/ctrlProp1.xml": props},
    )
    (control,) = xlio.open(io.BytesIO(data))["Data"].controls
    assert control.properties is not None
    assert (control.properties.val, control.properties.min, control.properties.max) == (5, 0, 10)


@bounded(seconds=60)
def test_crafted_vml_text_is_read_in_linear_time():
    nested = b"<font size='200'>" * 200_000 + b"x" + b"</font>" * 200_000
    many = b"<div><b>y</b></div>" * 200_000
    start = time.perf_counter()
    assert len(_vml_text(b"<v:textbox>" + nested + b"</v:textbox>")) == 1
    assert len(_vml_text(b"<v:textbox>" + many + b"</v:textbox>")) == 200_000
    unclosed = b"<x:ClientData>" + b"<x:Sel>1" * 200_000 + b"</x:ClientData>"
    assert len(_client_fields(unclosed)) == 200_000
    assert time.perf_counter() - start < 20


# The controls fixture, as Excel 16 for Mac saved ten controls written as VML only ---------------

CONTROLS = PRESERVE.parent / "controls.xlsx"


def saved():
    sheet = xlio.open(CONTROLS)["Controls"]
    assert sheet.legacy_drawing is not None
    shapes = {s.id: s for s in sheet.legacy_drawing.shapes}
    return {c.name: (c, shapes[f"_x0000_s{c.shape_id}"]) for c in sheet.controls}, sheet


def test_excel_writes_both_copies_of_every_control():
    controls, sheet = saved()
    assert [(c.properties.object_type, v.object_type) for c, v in controls.values()] == [
        ("Button", "Button"), ("CheckBox", "Checkbox"), ("Radio", "Radio"), ("Drop", "Drop"),
        ("List", "List"), ("List", "List"), ("Spin", "Spin"), ("Scroll", "Scroll"),
        ("GBox", "GBox"), ("Label", "Label"),
    ]  # fmt: skip
    assert all(c.anchor is not None for c, _ in controls.values())
    assert not [u for u in sheet.unparsed if u.path == "worksheet/AlternateContent"]


def test_states_in_both_copies():
    controls, _ = saved()
    check, vml = controls["Check Box 2"]
    assert (check.properties.checked, check.properties.fmla_link) == ("Checked", "$A$1")
    assert ("Checked", "1") in vml.client_fields
    radio = controls["Option Button 3"][0].properties
    assert (radio.checked, radio.first_button) == ("Checked", True)
    drop = controls["Drop Down 4"][0].properties
    assert (drop.sel, drop.drop_lines, drop.drop_style, drop.fmla_range) == (
        3, 4, "combo", "$D$1:$D$5",
    )  # fmt: skip
    single, multi = controls["List Box 5"][0].properties, controls["List Box 6"][0].properties
    assert (single.sel, single.sel_type, multi.sel, multi.multi_sel) == (2, None, 0, "")
    assert ("SelType", "Multi") in controls["List Box 6"][1].client_fields
    spin = controls["Spinner 7"][0].properties
    assert (spin.val, spin.min, spin.max, spin.fmla_link) == (5, None, 10, "$A$4")
    scroll = controls["Scroll Bar 8"][0].properties
    assert (scroll.val, scroll.max, scroll.page, scroll.horiz, scroll.dx) == (30, 100, 10, True, 16)


def test_captions():
    controls, _ = saved()
    button = controls["Button 1"][1].text
    assert [(r.text, r.face, r.size, r.color, r.bold) for r in button] == [
        ("Press ", "Calibri", 11.0, "#000000", False),
        ("here", "Arial", 14.0, "#FF0000", True),
    ]
    assert [r.text for r in controls["Label 10"][1].text] == ["A label"]  # wrapped by Excel
    assert [r.text for r in controls["Group Box 9"][1].text] == ["Group"]
    assert controls["Drop Down 4"][1].text == ()


def test_every_vml_shape_element_is_read_with_its_tag():
    data = (
        b'<xml><v:shapetype id="_x0000_t201" coordsize="21600,21600"/>'
        b'<v:shape id="_x0000_s1025"><x:ClientData ObjectType="Button"/></v:shape>'
        b'<v:rect id="_x0000_s1026"><x:ClientData ObjectType="Drop"><x:Sel>2</x:Sel>'
        b"</x:ClientData></v:rect>"
        b'<v:roundrect id="_x0000_s1027" arcsize="10923f"><x:ClientData ObjectType="GBox"/>'
        b"</v:roundrect>"
        b'<v:oval id="_x0000_s1028"><x:ClientData ObjectType="Radio"/></v:oval>'
        b'<v:line id="_x0000_s1029" from="0,0" to="10,10"><x:ClientData ObjectType="Label"/>'
        b"</v:line>"
        b'<v:image id="_x0000_s1030"/></xml>'
    )
    vml = xlio.open(io.BytesIO(vml_package(data)))["Data"].legacy_drawing
    assert [(s.tag, s.id, s.object_type) for s in vml.shapes] == [
        ("shape", "_x0000_s1025", "Button"), ("rect", "_x0000_s1026", "Drop"),
        ("roundrect", "_x0000_s1027", "GBox"), ("oval", "_x0000_s1028", "Radio"),
        ("line", "_x0000_s1029", "Label"), ("image", "_x0000_s1030", None),
    ]  # fmt: skip
    assert vml.shapes[1].client_fields == (("Sel", "2"),)
    assert vml.shapes[2].attributes["arcsize"] == "10923f"


def test_controls_excel_made_each_with_its_vml_element():
    sheet = xlio.open(PRESERVE.parent.parent / "vml_elements" / "made.xlsx")["One"]
    vml = sheet.legacy_drawing
    assert vml is not None
    tags = {s.object_type: s.tag for s in vml.shapes}
    assert tags == {
        "Button": "shape",
        "Checkbox": "shape",
        "Radio": "shape",
        "Drop": "rect",
        "List": "shape",
        "Spin": "shape",
        "Scroll": "shape",
        "GBox": "shape",
        "Label": "shape",
    }  # fmt: skip (capture vml_elements)
    ids = {s.id for s in vml.shapes}
    assert len(sheet.controls) == 9
    assert all(f"_x0000_s{c.shape_id}" in ids for c in sheet.controls)
    (drop,) = [c for c in sheet.controls if c.properties and c.properties.object_type == "Drop"]
    assert drop.properties is not None
