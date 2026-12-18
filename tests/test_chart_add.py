"""A chart added to a sheet from its part's bytes (``Sheet.add_chart``)."""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import pytest

import xlio
import xlio.edit
from tests.test_pivot_refresh import CAPTURES, _rows
from xlio._drawing import Anchor, Marker

EXCEL = Path(__file__).parent / "files" / "excel"
DRAWINGS = EXCEL / "drawings.xlsx"  # Excel's save: a sheet with pictures, a chart, a text box
BOOK = EXCEL / "book_base.xlsx"  # Excel's save: sheets without drawings
CS = "http://schemas.microsoft.com/office/drawing/2012/chartStyle"
HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
STYLE = f'{HEAD}<cs:chartStyle xmlns:cs="{CS}" id="201"/>'.encode()
COLORS = f'{HEAD}<cs:colorStyle xmlns:cs="{CS}" meth="cycle" id="10"/>'.encode()
BOX = xlio.edit.DrawingBox(
    Anchor("twoCell", from_=Marker(1, 0, 1, 0), to=Marker(8, 0, 15, 0)), 0, 0, 0, 0
)


def _parts(path: Path | bytes) -> dict[str, bytes]:
    data = path.read_bytes() if isinstance(path, Path) else path
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        return {n: z.read(n) for n in z.namelist()}


CHART = _parts(DRAWINGS)["xl/charts/chart1.xml"]  # Excel's own chart part


def _added(path: Path, sheet: str, *calls: dict[str, object]) -> tuple[bytes, list[object]]:
    out = io.BytesIO()
    with xlio.edit.open(path) as package:
        got = [package.sheet(sheet).add_chart(**{"chart": CHART, "box": BOX, **c}) for c in calls]
        package.save_to(out)
    return out.getvalue(), got


def test_a_chart_joins_a_drawing_numbered_as_excel_numbers_its_objects():
    data, (added,) = _added(DRAWINGS, "Drawings", {})
    assert added == xlio.edit.AddedChart("xl/charts/chart2.xml", 7, "Chart 6", None, None)
    stored, parts = _parts(DRAWINGS), _parts(data)
    assert parts["xl/charts/chart2.xml"] == CHART
    changed = {n for n in parts if stored.get(n) != parts[n]}
    assert changed == {"xl/charts/chart2.xml", "xl/drawings/drawing1.xml",
                       "xl/drawings/_rels/drawing1.xml.rels", "[Content_Types].xml"}  # fmt: skip
    assert parts["xl/drawings/drawing1.xml"].startswith(
        stored["xl/drawings/drawing1.xml"][: stored["xl/drawings/drawing1.xml"].rindex(b"</")]
    )
    assert (
        b'<Override PartName="/xl/charts/chart2.xml" ContentType="application/vnd.'
        b'openxmlformats-officedocument.drawingml.chart+xml"/>' in parts["[Content_Types].xml"]
    )
    with xlio.open(io.BytesIO(data)) as book:
        charts = book["Drawings"].charts
        assert [c.part for c in charts] == ["xl/charts/chart1.xml", "xl/charts/chart2.xml"]
        frame = charts[1].frame
        assert frame is not None
        assert (frame.name, frame.id) == ("Chart 6", 7)
        assert charts[1].references == charts[0].references


def test_a_sheet_without_a_drawing_is_given_one():
    data, (added,) = _added(BOOK, "One", {})
    assert (added.id, added.name) == (2, "Chart 1")
    stored, parts = _parts(BOOK), _parts(data)
    assert {n for n in stored if stored[n] != parts[n]} <= {
        "[Content_Types].xml",
        "xl/worksheets/sheet1.xml",
        "xl/worksheets/_rels/sheet1.xml.rels",
    }
    assert re.search(rb'<drawing r:id="rId\d+"/>', parts["xl/worksheets/sheet1.xml"])
    with xlio.open(io.BytesIO(data)) as book:
        (chart,) = book["One"].charts
        assert chart.part == added.part


def test_its_style_and_colors_parts_are_numbered_as_the_chart_and_related_in_order():
    data, (added,) = _added(DRAWINGS, "Drawings", {"style": STYLE, "colors": COLORS})
    assert (added.style_part, added.colors_part) == (
        "xl/charts/style2.xml",
        "xl/charts/colors2.xml",
    )
    parts = _parts(data)
    assert (parts["xl/charts/style2.xml"], parts["xl/charts/colors2.xml"]) == (STYLE, COLORS)
    rels = re.findall(rb'Id="(rId\d+)" Type="[^"]*/(\w+)" Target="([^"]+)"',
                      parts["xl/charts/_rels/chart2.xml.rels"])  # fmt: skip
    assert rels == [
        (b"rId1", b"chartStyle", b"style2.xml"),
        (b"rId2", b"chartColorStyle", b"colors2.xml"),
    ]
    types = parts["[Content_Types].xml"]
    assert b'/xl/charts/style2.xml" ContentType="application/vnd.ms-office.chartstyle+xml"' in types
    assert (
        b'/xl/charts/colors2.xml" ContentType="application/vnd.ms-office.chartcolorstyle+xml"'
        in types
    )


def test_two_charts_take_the_next_ids_and_a_name_and_alt_text_as_given():
    data, (one, two) = _added(BOOK, "One", {"name": "Sales", "description": 'A "chart"'}, {})
    assert (one.part, one.id, one.name) == ("xl/charts/chart1.xml", 2, "Sales")
    assert (two.part, two.id, two.name) == ("xl/charts/chart2.xml", 3, "Chart 2")
    drawing = next(
        d for n, d in _parts(data).items() if re.fullmatch(r"xl/drawings/drawing\d+\.xml", n)
    )
    assert b'name="Sales" descr="A &quot;chart&quot;"' in drawing


def test_the_added_chart_is_changed_in_the_same_edit():
    out = io.BytesIO()
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(CHART, box=BOX)
        with xlio.open(DRAWINGS) as book:
            (ref,) = book["Drawings"].charts[0].references
        package.chart(added.part).set_reference(ref.where, "One!$A$1:$A$4")
        package.save_to(out)
    with xlio.open(out) as book:
        (chart,) = book["One"].charts
        assert [r.text for r in chart.references] == ["One!$A$1:$A$4"]


@pytest.mark.parametrize(
    ("call", "message"),
    [({"chart": b"not xml"}, "chart: not XML"), ({"chart": STYLE}, "not a chart part"),
     ({"style": COLORS}, "not a chart's style part"), ({"colors": b"<a/>"}, "colors part")],
)  # fmt: skip
def test_a_part_not_of_its_kind_is_refused(call, message):
    with xlio.edit.open(BOOK) as package, pytest.raises(ValueError, match=message):
        package.sheet("One").add_chart(**{"chart": CHART, "box": BOX, **call})


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize(
    ("case", "frames"),
    [("drawing", ["Picture 1", "Picture 2", "Picture 3", "Chart 4", "TextBox 5", "Chart 6"]),
     ("no_drawing", ["Chart 1"]), ("chart_sheet", ["Chart 1"])],
)  # fmt: skip
def test_excel_opens_a_workbook_a_chart_was_added_to_and_keeps_its_frame(folder, case, frames):
    rows = _rows(CAPTURES / folder / "chart_add.tsv", case)
    assert rows
    assert not [r for r in rows if r[0] == "refused"]
    (drawing,) = [r[2] for r in rows if r[0] == "part" and r[1] == "xl/drawings/drawing1.xml"]
    assert re.findall(r'<xdr:cNvPr id="\d+" name="([^"]*)"', drawing) == frames


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize(
    "kind", ["barChart_col", "barChart_bar", "lineChart", "pieChart", "scatterChart"]
)
def test_excel_opens_each_template_added_with_its_style_and_colors(folder, kind):
    rows = _rows(CAPTURES / folder / "chart_add.tsv", f"template_{kind}")
    assert rows
    assert not [r for r in rows if r[0] == "refused"]
    names = {r[1] for r in rows if r[0] == "name"}
    assert {"xl/charts/chart1.xml", "xl/charts/style1.xml", "xl/charts/colors1.xml"} <= names
    (drawing,) = [r[2] for r in rows if r[0] == "part" and r[1] == "xl/drawings/drawing1.xml"]
    assert re.findall(r'<xdr:cNvPr id="\d+" name="([^"]*)"', drawing) == ["Chart 1"]


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize(
    "kind", ["barChart_col", "barChart_bar", "lineChart", "pieChart", "scatterChart"]
)
def test_excel_opens_each_template_added_without_style_or_colors_and_writes_none(folder, kind):
    rows = _rows(CAPTURES / folder / "chart_add.tsv", f"bare_{kind}")
    assert rows
    assert not [r for r in rows if r[0] == "refused"]
    names = {r[1] for r in rows if r[0] == "name"}
    assert "xl/charts/chart1.xml" in names
    assert not {n for n in names if re.fullmatch(r"xl/charts/(style|colors)\d+\.xml", n)}


_DATA = re.compile(r"<c:(tx|cat|val|xVal|yVal)>.*?</c:\1>")
_SUFFIX = re.compile(r'(uniqueId val="\{[0-9A-F]{8})-[^"]*"')


def _series_shapes(xml: str) -> list[str]:
    """Each series' XML, its data and the chart's random id suffix left out."""
    return [_SUFFIX.sub(r'\1-"', _DATA.sub("", s)) for s in re.findall(r"<c:ser>.*?</c:ser>", xml)]


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize(
    ("kind", "group"),
    [("barChart", "chart/plotArea/barChart"), ("lineChart", "chart/plotArea/lineChart"),
     ("scatterChart", "chart/plotArea/scatterChart")],
)  # fmt: skip
@pytest.mark.parametrize("parts", ["excel's", "none"])
def test_series_added_are_formatted_by_their_position_as_excel_formats_them(
    folder, kind, group, parts
):
    """With a colors part of the values measured of Excel's (capture ``chart_template``), and
    with none: xlio's statement of Excel's default colors."""
    from capture import chart_template

    name = {"barChart": "barChart_col"}.get(kind, kind)
    colors = (chart_template.measured_part(name, "xl/charts/colors1.xml") if parts != "none"
              else None)  # fmt: skip
    out = io.BytesIO()
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(
            xlio.chart_template(kind),  # type: ignore[arg-type]
            box=BOX,
            colors=colors,
        )
        places = [package.chart(added.part).add_series(group) for _ in range(6)]
        package.save_to(out)
    assert places == [f"{group}/ser[{k}]" for k in range(1, 7)]
    ours = _series_shapes(_parts(out.getvalue())[added.part].decode())
    case = {"barChart": "barChart_col_7"}.get(kind, f"{kind}_7")
    (excel,) = [r[2] for r in _rows(CAPTURES / folder / "chart_template_series.tsv", case)
                if r[0] == "part" and r[1] == "xl/charts/chart1.xml"]  # fmt: skip
    assert ours == _series_shapes(excel)


def test_a_series_added_takes_its_data_in_the_same_edit():
    out = io.BytesIO()
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(xlio.chart_template("lineChart"), box=BOX)
        chart = package.chart(added.part)
        place = chart.add_series("chart/plotArea/lineChart")
        chart.set_data(f"{place}/val", "numRef", reference="One!$C$2:$C$4")
        package.save_to(out)
    with xlio.open(out) as book:
        (read,) = book["One"].charts
        assert [s.val.reference for s in read.series if s.val] == [
            "Data!$B$2:$B$4",
            "One!$C$2:$C$4",
        ]


def test_a_place_without_a_series_to_copy_is_refused():
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(CHART, box=BOX)
        with pytest.raises(KeyError, match="no chart group"):
            package.chart(added.part).add_series("chart/plotArea/lineChart")


@pytest.mark.parametrize("folder", ["windows", ""])
def test_sixty_series_take_every_variation_and_then_the_first_again(folder):
    out = io.BytesIO()
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(xlio.chart_template("barChart"), box=BOX)
        for _ in range(59):
            package.chart(added.part).add_series("chart/plotArea/barChart")
        package.save_to(out)
    ours = _series_shapes(_parts(out.getvalue())[added.part].decode())
    rows = _rows(CAPTURES / folder / "chart_template_series.tsv", "barChart_col_60")
    (excel,) = [r[2] for r in rows if r[0] == "part" and r[1] == "xl/charts/chart1.xml"]
    assert ours == _series_shapes(excel)
