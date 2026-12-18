"""Drawings and charts as openpyxl and XlsxWriter write them, edited.

openpyxl writes a drawing and a chart under a default namespace, ``<row>3</row>`` and ``<x />``,
and both leave out elements Excel always writes.
"""

from __future__ import annotations

import dataclasses
import functools
import io
import re
import xml.etree.ElementTree as ET

import pytest
from capture import other_writers as suite

import xlio
import xlio.edit
from tests.test_pivot_chart_unlink import _parts
from tests.test_pivot_refresh import CAPTURES, _rows
from xlio import _markup

WRITERS = ("openpyxl", "xlsxwriter")
C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
A = "http://schemas.openxmlformats.org/drawingml/2006/main"


@functools.cache
def _book(writer: str) -> bytes:
    pytest.importorskip(writer)
    return suite.book(writer)


def _edited(writer: str, case: str) -> bytes:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(_book(writer))) as package:
        suite.CASES[case](package)
        package.save_to(out)
    return out.getvalue()


def _drawn(data: bytes, sheet: str) -> list[tuple]:
    """Each drawing object of a sheet: its kind, name, anchor and what it shows."""
    with xlio.open(io.BytesIO(data)) as book:
        drawing = book[sheet].drawing
        if drawing is None:
            return []
        charts = {c.frame.id: len(c.series) for c in book[sheet].charts if c.frame is not None}
        return [
            (o.kind, o.anchor, charts.get(o.id) if o.picture is None else o.picture.embed_part)
            for o in drawing.objects
        ]


def _shifted(anchor: xlio.Anchor, rows: int, columns: int) -> xlio.Anchor:
    def moved(m: xlio.Marker | None) -> xlio.Marker | None:
        return m and dataclasses.replace(m, row=m.row + rows, column=m.column + columns)

    return dataclasses.replace(anchor, from_=moved(anchor.from_), to=moved(anchor.to))


@pytest.mark.parametrize("writer", WRITERS)
def test_a_block_s_drawings_are_copied_to_another_sheet(writer):
    before = _drawn(_book(writer), "One")
    after = _edited(writer, "copy_across")
    # XlsxWriter's third picture is fixed to the sheet, which Excel does not copy
    going = [x for x in before if x[1].edit_as != "absolute"]
    assert _drawn(after, "One") == before
    assert len(going) >= 4
    assert _drawn(after, "Two") == [(k, _shifted(a, 2, 1), shown) for k, a, shown in going]


@pytest.mark.parametrize("writer", WRITERS)
def test_a_block_s_drawings_are_copied_on_their_sheet_and_moved(writer):
    before = _drawn(_book(writer), "One")
    here = _drawn(_edited(writer, "copy_here"), "One")
    assert here[: len(before)] == before
    assert len(here) == 2 * len(before) - (writer == "xlsxwriter")
    moved = _edited(writer, "move_across")
    assert _drawn(moved, "One") == [x for x in before if x[1].edit_as == "absolute"]
    assert len(_drawn(moved, "Two")) + len(_drawn(moved, "One")) == len(before)


def test_a_copy_keeps_the_spelling_of_its_source():
    from tests.test_chart_add import BOX, CHART

    parts = _parts(_edited("openpyxl", "copy_here"))
    drawing = parts["xl/drawings/drawing1.xml"]
    assert b"xdr:" not in drawing
    first = _parts(_book("openpyxl"))["xl/drawings/drawing1.xml"]
    assert drawing.startswith(first[: first.rindex(b"</wsDr>")])  # the originals byte for byte
    # into a drawing that binds other prefixes: what it uses declared on the copy
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(_book("openpyxl"))) as package:
        package.sheet("Two").add_chart(CHART, box=BOX)
        package.save_to(out)
    with xlio.edit.open(io.BytesIO(out.getvalue())) as package:
        package.sheet("Two").copy_drawings(
            "One", "C1:F18", rows=40, columns=0, column_width=suite.size, row_height=suite.size
        )
        out = io.BytesIO()
        package.save_to(out)
    drawings = [v for n, v in _parts(out.getvalue()).items()
                if re.fullmatch(r"xl/drawings/drawing\d+\.xml", n)]  # fmt: skip
    (two,) = [d for d in drawings if b"<xdr:wsDr" in d]
    assert b"<row>" in two
    assert [k for k, _, _ in _drawn(out.getvalue(), "Two")] == ["chart", "picture", "picture"]


@pytest.mark.parametrize("writer", WRITERS)
@pytest.mark.parametrize("case", [c for c in suite.CASES if c.startswith("chart_")])
def test_a_chart_changes_as_its_excel_spelling_does(writer, case):
    """The same change of the same chart spelled as Excel spells it reads the same."""
    plain = io.BytesIO()
    with xlio.edit.open(io.BytesIO(_book(writer))) as package:
        data = package.read(suite.CHART)
        package.set(suite.CHART, _as_excel(data))
        package.save_to(plain)
    theirs = _parts(_edited(writer, case))[suite.CHART]
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(plain.getvalue())) as package:
        suite.CASES[case](package)
        package.save_to(out)
    ours = _parts(out.getvalue())[suite.CHART]
    assert ET.canonicalize(theirs, rewrite_prefixes=True) == ET.canonicalize(
        ours, rewrite_prefixes=True)  # fmt: skip
    assert theirs != data
    if writer == "openpyxl":  # its spelling kept
        assert b"<c:" not in theirs
        assert b"xmlns:c=" not in theirs
        assert not re.search(rb"[^ ]/>", theirs)


def _as_excel(data: bytes) -> bytes:
    """A chart part written whole again under ``c:`` and ``a:``, ``/>`` without a space."""
    ET.register_namespace("c", C)
    ET.register_namespace("a", A)
    text = ET.tostring(ET.fromstring(data), encoding="unicode", short_empty_elements=True)
    if "xmlns:a=" not in text:
        text = text.replace("<c:chartSpace", f'<c:chartSpace xmlns:a="{A}"', 1)
    return text.replace(" />", "/>").encode()


@pytest.mark.parametrize("folder", ["windows", ""])
def test_excel_opens_every_edit_without_a_repair(folder):
    path = CAPTURES / folder / f"{suite.SUITE}.tsv"
    for name in suite.NAMES:
        rows = _rows(path, name)
        assert rows
        assert all(kind == "part" for kind, _, _ in rows), name


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize("writer", WRITERS)
def test_excel_keeps_what_each_edit_changed(writer, folder):
    """Excel's copy of each chart against its copy of the file unedited."""
    path = CAPTURES / folder / f"{suite.SUITE}.tsv"

    def charts(case: str) -> list[str]:
        return [_RANDOM.sub("", x) for _, n, x in _rows(path, f"{writer}_{case}") if "charts/" in n]

    plain = set(charts("none"))
    for case, kept in KEPT.items():
        (changed,) = [x for x in charts(case) if x not in plain]
        assert re.search(kept, changed), case
    for case in ("copy_here", "copy_across"):
        assert len(charts(case)) == 4
    assert len(charts("removed")) == 1


_RANDOM = re.compile(r'(?:axId|crossAx) val="\d+"|uniqueId val="[^"]*"')
# what Excel's copy holds after an edit
KEPT = {
    "chart_reference": r"<c:val><c:numRef><c:f>One!\$B\$2:\$B\$3<",
    "chart_data": r"<c:val><c:numRef><c:f>One!\$B\$2:\$B\$3<",
    "chart_series": r"</c:ser><c:ser>",
    "chart_legend": r'<c:legendPos val="b"/>',
    "chart_title": r"<a:t>Total &amp;(?:amp;)? more</a:t>",
    "chart_axis_title": r"<c:valAx>.*<a:t>Units</a:t>",
    "chart_group": r'<c:gapWidth val="80"/><c:overlap val="10"/>',
    "chart_stacked": r'<c:grouping val="stacked"/>',
    "chart_percent": r'<c:grouping val="percentStacked"/>',
    "chart_bounds": r'<c:max val="9"/><c:min val="1"/>.*formatCode="0.0".*<c:majorUnit val="2"/>',
    "chart_grid": r"<c:minorGridlines",
    "chart_reversed": r'<c:orientation val="maxMin"/>',
    "chart_text_axis": r'<c:auto val="0"/>',
    "chart_log": r'<c:logBase val="10"/>',
    "chart_labels": r'<c:dLblPos val="outEnd"/>',
    "chart_color": r'<c:spPr><a:solidFill><a:srgbClr val="C00000"/>',
    "chart_line": r"<c:lineChart>|<c:barChart>",
}


def test_one_reference_set_leaves_every_other_byte():
    stored = _parts(_book("openpyxl"))[suite.CHART]
    changed = _parts(_edited("openpyxl", "chart_reference"))[suite.CHART]
    a, b = (re.sub(rb"<val><numRef>.*?</f>", b"", x) for x in (stored, changed))
    assert a == b


@pytest.mark.parametrize(
    ("text", "kept"),
    [
        (b'<chartSpace xmlns="%s"><chart /></chartSpace>', True),
        (b'<x:chartSpace xmlns:x="%s"><x:chart/></x:chartSpace>', True),
        (b"<x:chartSpace xmlns:x='%s'><x:chart a='1'/></x:chartSpace>", True),
        (b'<chartSpace xmlns="%s"><a:p xmlns:a="' + A.encode() + b'"/></chartSpace>', True),
        (b'<c:chartSpace xmlns:c="%s"><c:chart/><c:lang val="en" /></c:chartSpace>', False),
        (b'<chartSpace xmlns="%s" xmlns:y="%s"><y:chart /></chartSpace>', False),
    ],
)
def test_a_spelling_comes_back_where_it_is_one(text, kept):
    data = text.replace(b"%s", C.encode())
    spelled = _markup.Respelled(data, "x", {"c": C, "a": A})
    assert spelled.data.startswith(b"<c:chartSpace")
    assert b"<chart" not in spelled.data
    back = spelled.back(spelled.data)
    assert (back == data) is kept
    assert ET.canonicalize(back, rewrite_prefixes=True) == ET.canonicalize(
        spelled.data if not kept else data, rewrite_prefixes=True)  # fmt: skip


def test_a_prefix_that_names_another_namespace_is_refused():
    data = b'<x:chartSpace xmlns:x="%s" xmlns:c="urn:other"/>' % C.encode()
    with pytest.raises(ValueError, match="'c' names another namespace"):
        _markup.Respelled(data, "x", {"c": C, "a": A})


def test_an_element_is_fitted_where_prefixes_differ():
    scope = {"": "urn:a", "r": "urn:r", "m": "urn:m", "unused": "urn:u"}
    held = b'<a><b r:id="1"/><m:c Requires="m"/></a>'
    assert _markup.fitted(held, "x", scope, scope) == held
    made = _markup.fitted(held, "x", scope, {"r": "urn:r", "m": "urn:n"})
    assert made == b'<a xmlns="urn:a" xmlns:m="urn:m"><b r:id="1"/><m:c Requires="m"/></a>'


@pytest.mark.parametrize("data", [b"<a><b:c/></a>", b"<a", b"<!DOCTYPE a><a/>", b"\xff\xfe<\0"])
def test_a_part_that_cannot_be_read_is_refused(data):
    with pytest.raises(xlio.PackageError):
        _markup.parse(data, "x")


@pytest.mark.parametrize("writer", WRITERS)
def test_a_title_removed_is_marked_deleted_where_the_file_holds_no_mark(writer):
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(_book(writer))) as package:
        assert b"autoTitleDeleted" not in package.read(suite.CHART)
        package.chart(suite.CHART).set_title()
        package.save_to(out)
    root = ET.fromstring(_parts(out.getvalue())[suite.CHART])
    chart = root.find(f"{{{C}}}chart")
    assert [e.tag.rpartition("}")[2] for e in chart][:2] == ["autoTitleDeleted", "plotArea"]
    assert chart[0].attrib == {"val": "1"}


def test_a_shape_s_and_a_slicer_s_anchor_go_into_openpyxl_s_drawing():
    """What xlio writes there declares the prefixes the drawing does not."""
    from xlio._pictures_write import XDR
    from xlio._pictures_write import A as DRAWN
    from xlio._slicer_parts import _MC

    root = _markup.parse(_parts(_book("openpyxl"))["xl/drawings/drawing1.xml"], "x")
    held = (f'<xdr:oneCellAnchor><mc:AlternateContent xmlns:mc="{_MC}"><mc:Choice Requires="a14" '
            'xmlns:a14="urn:x"><a:x/></mc:Choice></mc:AlternateContent></xdr:oneCellAnchor>'
            ).encode()  # fmt: skip
    made = _markup.fitted(held, "x", {"xdr": XDR, "a": DRAWN}, root.scope)
    assert made.startswith(f'<xdr:oneCellAnchor xmlns:xdr="{XDR}"><mc:'.encode())
    assert root.uri == XDR
