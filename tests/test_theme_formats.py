"""The theme's format scheme and a shape's theme style reference, as Excel saved them.

``shapes.xlsx`` carries the Office 2007-2010 theme, ``aptos_base.xlsx`` the current Office theme;
both were saved by Excel 16 for Mac (``capture/fixtures.py``).
"""

from __future__ import annotations

import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

import xlio
from xlio import DrawingColor, DrawingFill
from xlio._drawing import _FontRef, _shape_style, _StyleRef
from xlio._theme import _format_scheme

EXCEL = Path(__file__).parent / "files" / "excel"
PH = DrawingColor("schemeClr", "phClr")


def scheme(name: str):
    with zipfile.ZipFile(EXCEL / name) as z:
        root = ET.fromstring(z.read("xl/theme/theme1.xml"))
    found = _format_scheme(root)
    assert found is not None
    return found


def test_office_2007_scheme():
    formats = scheme("shapes.xlsx")
    assert formats.name == "Office 2007 - 2010"
    assert [f.kind for f in formats.fills] == ["solidFill", "gradFill", "gradFill"]
    assert formats.fills[0] == DrawingFill("solidFill", color=PH)
    gradient = formats.fills[1]
    assert (gradient.angle, gradient.scaled, gradient.rotate_with_shape) == (270.0, True, True)
    assert [s.position for s in gradient.stops] == [0.0, 0.35, 1.0]
    assert gradient.stops[0].color == DrawingColor(
        "schemeClr", "phClr", modifiers=(("tint", "50000"), ("satMod", "300000"))
    )
    assert [line.width for line in formats.lines] == [9525, 25400, 38100]
    assert {(ln.cap, ln.compound, ln.alignment, ln.dash) for ln in formats.lines} == {
        ("flat", "sng", "ctr", "solid")
    }
    assert [e.effects for e in formats.effects] == [
        ("outerShdw",), ("outerShdw",), ("outerShdw",),
    ]  # fmt: skip
    shadow = formats.effects[0].shadow
    assert shadow is not None
    assert (shadow.blur, shadow.distance, shadow.direction) == (40000, 20000, 90.0)
    assert [f.kind for f in formats.background_fills] == ["solidFill", "gradFill", "gradFill"]


def test_current_office_scheme():
    formats = scheme("aptos_base.xlsx")
    assert formats.name == "Office"
    assert [line.width for line in formats.lines] == [12700, 19050, 25400]
    assert [ln.join for ln in formats.lines] == ["miter"] * 3
    assert [e.effects for e in formats.effects] == [(), (), ("outerShdw",)]
    assert formats.effects[0].shadow is None
    shadow = formats.effects[2].shadow
    assert shadow is not None
    assert (shadow.blur, shadow.distance, shadow.alignment) == (57150, 19050, "ctr")
    assert [f.kind for f in formats.background_fills] == ["solidFill", "solidFill", "gradFill"]


def test_a_theme_without_a_format_scheme():
    assert (
        _format_scheme(ET.fromstring('<a:theme xmlns:a="urn:a"><a:themeElements/></a:theme>'))
        is None
    )


def test_shape_style_reference():
    shape = xlio.open(EXCEL / "shapes.xlsx")["Shapes"].drawing.objects[-1].shape
    assert shape is not None
    assert shape.style is not None
    style = _shape_style(shape.style)
    assert style.line == _StyleRef(
        2, DrawingColor("schemeClr", "accent1", modifiers=(("shade", "50000"),))
    )
    assert style.fill == _StyleRef(1, DrawingColor("schemeClr", "accent1"))
    assert style.effect == _StyleRef(0, DrawingColor("schemeClr", "accent1"))
    assert style.font == _FontRef("minor", DrawingColor("schemeClr", "lt1"))


def test_a_style_with_bad_numbers_and_no_font():
    style = _shape_style(
        ET.fromstring('<s xmlns:a="urn:a"><a:lnRef idx="x"/><a:fillRef idx="1001"/></s>')
    )
    assert style.line == _StyleRef(None, None)
    assert style.fill == _StyleRef(1001, None)
    assert (style.effect, style.font) == (None, None)
