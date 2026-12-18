"""A chart sheet added from a chart's bytes (``Package.add_chart_sheet``), as Excel writes a chart
moved to a new sheet (capture ``chart_features``, case ``chart_sheet``, both platforms)."""

from __future__ import annotations

import io
import re

import pytest

import xlio
import xlio.edit
from tests.test_chart_add import BOOK, CHART, COLORS, STYLE, _parts
from tests.test_pivot_refresh import CAPTURES, _rows

_UID = re.compile(r'((?:xr:uid|id)=")\{[^"]*\}"')


def _excel(folder: str) -> dict[str, str]:
    rows = _rows(CAPTURES / folder / "chart_features.tsv", "chart_sheet")
    return {r[1]: _UID.sub(r"\1", r[2].replace("\\r\\n", "\r\n")) for r in rows if r[0] == "part"}


def _added(platform: str = "windows", **given: object) -> tuple[dict[str, str], object, bytes]:
    out = io.BytesIO()
    with xlio.edit.open(BOOK, platform=platform) as package:
        added = package.add_chart_sheet(CHART, **{"name": "Chart1", **given})
        package.save_to(out)
    parts = {n: _UID.sub(r"\1", d.decode()) for n, d in _parts(out.getvalue()).items()
             if not n.endswith(".bin")}  # fmt: skip
    return parts, added, out.getvalue()


@pytest.mark.parametrize(("platform", "folder"), [("windows", "windows"), ("mac", "")])
def test_its_parts_are_those_excel_writes(platform, folder):
    parts, added, _ = _added(platform)
    excel = _excel(folder)
    assert added == xlio.edit.AddedChart("xl/charts/chart1.xml", 2, "Chart 1", None, None)
    sheet = "xl/chartsheets/sheet1.xml"
    unselected = re.sub(r' tabSelected="1" zoomScale="\d+"', "", excel[sheet])
    assert parts[sheet] == unselected  # not selected, its zoom left to Excel
    drawing = "xl/drawings/drawing1.xml"
    assert parts[drawing].replace("\r\n", "\n") == excel[drawing].replace("\r\n", "\n")
    for rels in ("xl/chartsheets/_rels/sheet1.xml.rels", "xl/drawings/_rels/drawing1.xml.rels"):
        assert re.findall(r"<Relationship .*", parts[rels]) == re.findall(
            r"<Relationship .*", excel[rels])  # fmt: skip
    assert parts["xl/charts/chart1.xml"] == _UID.sub(r"\1", CHART.decode())


def test_the_workbook_lists_it_as_excel_does():
    parts, _, _ = _added()
    types = re.compile(r'<Override PartName="/xl/(?:chartsheets|drawings)/[^>]*>')
    assert sorted(types.findall(parts["[Content_Types].xml"])) == sorted(
        types.findall(_excel("windows")["[Content_Types].xml"])
    )
    kind = re.compile(r'Type="([^"]*/chartsheet)" Target="/?(?:xl/)?([^"]*)"')
    assert kind.findall(parts["xl/_rels/workbook.xml.rels"]) == kind.findall(
        _excel("windows")["xl/_rels/workbook.xml.rels"]
    )
    app = parts["docProps/app.xml"]
    headings = re.findall(r"<vt:lpstr>(Worksheets|Charts|Named Ranges)</vt:lpstr>", app)
    excel = re.findall(
        r"<vt:lpstr>(Worksheets|Charts)</vt:lpstr>", _excel("windows")["docProps/app.xml"]
    )
    assert [h for h in headings if h != "Named Ranges"] == excel == ["Worksheets", "Charts"]
    assert app.count("<vt:lpstr>Chart1</vt:lpstr>") == 1


@pytest.mark.parametrize(
    ("given", "place"),
    [({}, None), ({"before": "One"}, 0), ({"after": "One"}, 1)],
)
def test_it_goes_where_it_is_told_before_the_active_sheet_by_default(given, place):
    _, _, data = _added(**given)
    with xlio.open(BOOK) as book:
        names, active = [s.name for s in book.sheets], book.views[0].active_tab
    at = names.index("One") + place if place is not None else active
    with xlio.open(io.BytesIO(data)) as read:
        assert [s.name for s in read.sheets] == [*names[:at], "Chart1", *names[at:]]
        sheet = read["Chart1"]
        assert sheet.kind == "chartsheet"
        assert [c.frame.name for c in sheet.charts] == ["Chart 1"]
        assert read.sheets[read.views[0].active_tab].name == names[active]


def test_it_takes_the_style_parts_changes_and_the_active_place_in_one_edit():
    out = io.BytesIO()
    with xlio.edit.open(BOOK) as package:
        added = package.add_chart_sheet(CHART, name="Sales & costs", style=STYLE, colors=COLORS)
        assert (added.style_part, added.colors_part) == (
            "xl/charts/style1.xml", "xl/charts/colors1.xml")  # fmt: skip
        package.chart(added.part).set_legend("b")
        package.book.set_active_sheet("Sales & costs")
        package.save_to(out)
    parts = _parts(out.getvalue())
    assert b'<c:legendPos val="b"/>' in parts[added.part]
    assert b'tabSelected="1"' in parts["xl/chartsheets/sheet1.xml"]
    with xlio.open(out) as read:
        assert read.sheets[read.views[0].active_tab].name == "Sales & costs"
        assert not any(s.name != "Sales & costs" and s.views and s.views[0].tab_selected
                       for s in read.sheets if s.kind == "worksheet")  # fmt: skip


def test_two_are_numbered_apart():
    out = io.BytesIO()
    with xlio.edit.open(BOOK) as package:
        first = package.add_chart_sheet(CHART, name="A")
        second = package.add_chart_sheet(CHART, name="B", after="A")
        package.save_to(out)
    assert (first.part, second.part) == ("xl/charts/chart1.xml", "xl/charts/chart2.xml")
    assert {"xl/chartsheets/sheet1.xml", "xl/chartsheets/sheet2.xml"} <= set(_parts(out.getvalue()))


@pytest.mark.parametrize(
    ("given", "error", "message"),
    [({"before": "One", "after": "One"}, ValueError, "not both"),
     ({"before": "None such"}, KeyError, "None such"), ({"name": "one"}, ValueError, "named"),
     ({"name": "a/b"}, ValueError, "not a sheet name"), ({"style": CHART}, ValueError, "style")],
)  # fmt: skip
def test_a_refusal_leaves_the_package_as_it_was(given, error, message):
    out = io.BytesIO()
    with xlio.edit.open(BOOK) as package:
        with pytest.raises(error, match=message):
            package.add_chart_sheet(CHART, **{"name": "Chart1", **given})
        package.save_to(out)
    assert _parts(out.getvalue()) == _parts(BOOK)
