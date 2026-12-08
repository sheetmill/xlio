"""``copy_table``, ``copy_comments`` and ``copy_drawings`` against Excel's own (capture ``copies``).

Each case's copy, as Excel made it on both platforms (by keys and by the object model, which
agree), is made by xlio on the same base and compared part by part: the table copied, the notes,
threads and their boxes, the drawings' anchors, ids, names and images. Random ids are compared by
their pattern (new, the same where Excel repeats one), not their value; the boxes' positions in
points by how far they move, since Excel measures the base's own boxes again when it opens it.
"""

from __future__ import annotations

import io
import re
from pathlib import Path

import pytest
from capture import copies

import xlio
import xlio.edit

CAPTURES = Path(__file__).parent / "captures"
NAMES = {"table same": ["Sales3"], "table other": ["Sales3"], "table twice": ["Sales3", "Sales4"],
         "everything": ["Sales3"]}  # fmt: skip
SOURCES = ("E2", "E4")
# The base's sheets at Excel for Windows' default sizes: 48 points a column, 15 a row.
WINDOWS_SIZES = {"column_width": lambda sheet, k: 48.0, "row_height": lambda sheet, k: 15.0}
UID = re.compile(r"\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}")


def _captured(platform: str) -> dict[str, list[tuple[str, str, str]]]:
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    out: dict[str, list[tuple[str, str, str]]] = {}
    for line in (folder / "copies.tsv").read_text(encoding="utf-8").splitlines():
        if line and not line.startswith(("#", "case\t")):
            case, kind, index, xml = line.split("\t", 3)
            out.setdefault(case, []).append((kind, index, xml))
    return out


def _ours(tmp_path: Path, name: str) -> list[tuple[str, str, str]]:
    case = f"{name} by keys"
    _, _, source, dest = copies._split(case)
    base = copies.bases(tmp_path)[case]
    sheet_name, _, cell = dest.partition("!")
    dests = [dest, f"Data!{copies.TWICE_AT}"] if name == "table twice" else [dest]
    out = io.BytesIO()
    with xlio.edit.open(base) as package:
        from xlio._clear import parse_box

        box = parse_box(source)
        assert box is not None
        for k, d in enumerate(dests):
            sheet_name, _, cell = d.partition("!")
            to = parse_box(cell)
            assert to is not None
            rows, columns = to[0] - box[0], to[1] - box[1]
            sheet = package.sheet(sheet_name)
            if name in NAMES:
                sheet.copy_table("Data", "Sales", name=NAMES[name][k], row=to[0] + 0,
                                 column=to[1])  # fmt: skip
            sheet.copy_comments("Data", source, rows=rows, columns=columns, **WINDOWS_SIZES)
            sheet.copy_drawings("Data", source, rows=rows, columns=columns)
        package.save_to(out)
    return [(r[0], r[1], r[2]) for r in copies.records(out.getvalue())]


def _parts(records: list[tuple[str, str, str]], kind: str) -> dict[str, str]:
    """Sheet name -> the part of ``kind`` (``table``, ``comments``, ...) beside it, joined."""
    out: dict[str, str] = {}
    for sheet, index, xml in records:
        if index.split()[0] == kind and not index.startswith("drawing rels"):
            out[sheet] = out.get(sheet, "") + xml
    return out


def _tables(records: list[tuple[str, str, str]]) -> dict[str, str]:
    out = {}
    for _, index, xml in records:
        if index.startswith("table "):
            name = re.search(r' name="([^"]*)"', xml)
            assert name is not None
            plain = re.sub(r'\s(?:xr|xr3):uid="[^"]*"', "", xml)
            out[name[1]] = re.sub(r'\sdataDxfId="\d+"', "", plain)
    return out


def _dxf_count(records: list[tuple[str, str, str]]) -> int:
    xml = next(x for k, i, x in records if i == "dxfs")
    return len(re.findall(r"<dxf>", xml))


def _comments(xml: str) -> list[tuple[str, str, str]]:
    """(cell, author, text) of each note, a thread's placeholder author as ``tc``."""
    authors = re.findall(r"<author>(.*?)</author>", xml)
    out = []
    for m in re.finditer(r'<comment ref="([^"]*)" authorId="(\d+)"[^>]*>(.*?)</comment>', xml):
        author = authors[int(m[2])]
        text = "".join(re.findall(r"<t[^>]*>(.*?)</t>", m[3]))
        out.append((m[1], "tc" if author.startswith("tc=") else author, text))
    return out


def _threads(xml: str) -> list[tuple[str, str, str]]:
    return [(m[1], m[2], m[3]) for m in re.finditer(
        r'<threadedComment ref="([^"]*)" dT="([^"]*)" personId="[^"]*" id="[^"]*">'
        r"<text>(.*?)</text>", xml)]  # fmt: skip


def _shapes(xml: str) -> list[tuple[str, str, str, float, float]]:
    out = []
    for s in re.findall(r"<v:shape .*?</v:shape>", xml, re.S):
        anchor = re.sub(r"\s+|\\r\\n", "", re.search(r"<x:Anchor>(.*?)</x:Anchor>", s, re.S)[1])  # type: ignore[index]
        row = re.search(r"<x:Row>(\d+)", s)[1]  # type: ignore[index]
        col = re.search(r"<x:Column>(\d+)", s)[1]  # type: ignore[index]
        left = float(re.search(r"margin-left:([\d.]+)pt", s)[1])  # type: ignore[index]
        top = float(re.search(r"margin-top:([\d.]+)pt", s)[1])  # type: ignore[index]
        out.append((anchor, row, col, left, top))
    return out


def _anchors(xml: str) -> list[tuple[str, ...]]:
    out = []
    for a in re.findall(r"<xdr:(?:two|one)CellAnchor.*?</xdr:(?:two|one)CellAnchor>", xml):
        kind = a[5 : a.index(">")]
        markers = " ".join(re.findall(r"<xdr:(?:col|colOff|row|rowOff)>(\d+)", a))
        ext = re.findall(r'<xdr:ext cx="\d+" cy="\d+"/>', a)
        cnv = re.search(r'<xdr:cNvPr id="(\d+)" name="([^"]*)"', a)
        assert cnv is not None
        off = re.search(r"<a:off [^>]*/>", a)
        out.append((kind, markers, *ext, cnv[1], cnv[2], off[0] if off else ""))
    return out


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("name", list(copies.COPIES))
def test_copies_as_excel_pastes_them(tmp_path, platform, name):
    captured = _captured(platform)
    excel = captured[f"{name} by keys"]
    assert [(k, i) for k, i, _ in captured[f"{name} by object"]] == [(k, i) for k, i, _ in excel]
    ours = _ours(tmp_path, name)
    base = copies.records(copies.bases(tmp_path)[f"{name} by keys"].read_bytes())
    base_list = [(r[0], r[1], r[2]) for r in base]
    # tables: the copies as Excel's, a new differential format for each
    assert _tables(ours) == {n: t for n, t in _tables(excel).items() if n != "Sales"} | {
        "Sales": _tables(ours)["Sales"]
    }
    assert _dxf_count(ours) - _dxf_count(base_list) == _dxf_count(excel) - 1
    # notes and threads: the copies (not the sources, which Excel reads and measures again),
    # each with its source's text
    for sheet in ("Data", "Other"):
        ours_notes = _comments(_parts(ours, "comments").get(sheet, ""))
        excel_notes = _comments(_parts(excel, "comments").get(sheet, ""))
        assert [n[:2] for n in ours_notes] == [n[:2] for n in excel_notes], sheet
        for notes, own in ((ours_notes, ours), (excel_notes, excel)):
            sources = {n[1]: n[2] for n in _comments(_parts(own, "comments")["Data"])
                       if n[0] in SOURCES}  # fmt: skip
            assert all(n[2] == sources[n[1]] for n in notes), sheet
        ours_threads = [
            (r, t) for r, _, t in _threads(_parts(ours, "threadedComment").get(sheet, ""))
        ]
        excel_threads = [
            (r, t) for r, _, t in _threads(_parts(excel, "threadedComment").get(sheet, ""))
        ]
        assert ours_threads == excel_threads, sheet
        if platform == "windows":
            ours_shapes = _shapes(_parts(ours, "vmlDrawing").get(sheet, ""))
            excel_shapes = _shapes(_parts(excel, "vmlDrawing").get(sheet, ""))
            skip = 2 if sheet == "Data" else 0
            assert [s[:3] for s in ours_shapes[skip:]] == [s[:3] for s in excel_shapes[skip:]]
    # drawings
    for sheet in ("Data", "Other"):
        ours_anchors = _anchors(_parts(ours, "drawing").get(sheet, ""))
        excel_anchors = _anchors(_parts(excel, "drawing").get(sheet, ""))
        if platform == "mac":  # Excel for Mac measures the base's shapes again on opening it
            ours_anchors = [tuple(x for x in a if "ext" not in x)[:-1] for a in ours_anchors]
            excel_anchors = [tuple(x for x in a if "ext" not in x)[:-1] for a in excel_anchors]
        assert ours_anchors == excel_anchors, sheet


@pytest.mark.parametrize("name", ["notes same", "notes other"])
def test_a_note_box_moves_as_excel_moves_it(tmp_path, name):
    """The copy's box moves by the distance between the cells, at the sheets' sizes."""
    excel = _shapes(_parts(_captured("windows")["notes same by keys"], "vmlDrawing")["Data"])
    ours = _shapes(_parts(_ours(tmp_path, "notes same"), "vmlDrawing")["Data"])
    assert [(s[3] - ours[0][3], s[4] - ours[0][4]) for s in ours[2:]] == [
        (s[3] - excel[0][3], s[4] - excel[0][4]) for s in excel[2:]
    ]


def test_a_table_formula_names_the_copy():
    rename = __import__("xlio._copy_write", fromlist=["rename_table"]).rename_table
    assert rename("Sales[[#This Row],[Qty]]*2+SUM(sales[Qty])", "Sales", "T2") == (
        "T2[[#This Row],[Qty]]*2+SUM(T2[Qty])"
    )
    assert rename('"Sales"&Sales2[A]&[Sales]&Sales!A1&SALES()', "Sales", "T") == (
        '"Sales"&Sales2[A]&[Sales]&Sales!A1&SALES()'
    )


def test_refusals(tmp_path):
    base = copies.bases(tmp_path)["table same by keys"]
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        with pytest.raises(KeyError):
            sheet.copy_table("Data", "Nope", name="T9", row=20, column=1)
        with pytest.raises(ValueError, match="holds"):
            sheet.copy_table("Data", "Sales", name="sales", row=20, column=1)
        with pytest.raises(ValueError, match="leaves"):
            sheet.copy_comments("Data", "E1:E5", rows=-5, columns=0, **WINDOWS_SIZES)
        sheet.copy_table("Data", "Sales", name="Over", row=3, column=2)
        with pytest.raises(ValueError, match="overlaps"):
            package.save_to(io.BytesIO())
    with xlio.edit.open(base) as package:
        package.sheet("Data").copy_comments("Data", "E1:E5", rows=0, columns=0, **WINDOWS_SIZES)
        with pytest.raises(ValueError, match="has a note"):
            package.save_to(io.BytesIO())


def test_the_copies_read_back(tmp_path):
    out = tmp_path / "out.xlsx"
    base = copies.bases(tmp_path)["everything by keys"]
    with xlio.edit.open(base) as package:
        other = package.sheet("Other")
        other.copy_table("Data", "Sales", name="Copied", row=1, column=1)
        other.copy_comments("Data", "A1:I11", rows=0, columns=0, **WINDOWS_SIZES)
        other.copy_drawings("Data", "A1:I11", rows=0, columns=0)
        package.save(out)
    book = xlio.open(out)
    sheet = book["Other"]
    (table,) = sheet.tables
    assert (table.name, table.ref) == ("Copied", "A1:C6")
    assert [c.ref for c in sheet.comments] == ["E2", "E4"]
    assert [t.ref for t in sheet.threaded_comments] == ["E4"]
    assert sheet.drawing is not None
    assert len(sheet.drawing.objects) == 2
