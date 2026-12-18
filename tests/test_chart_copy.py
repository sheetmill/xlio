"""Charts copied with a block of cells and moved with one to another sheet.

Captures ``chart_copy_edges`` and, of xlcraft (https://github.com/sheetmill/xlcraft),
``chart_copy``, copied unchanged by ``capture/sibling_captures.py``; both platforms.
"""

from __future__ import annotations

import io
import re
from pathlib import Path

import pytest
from capture import chart_copy_edges

import xlio
import xlio.edit
from tests.test_chart_add import BOOK as PLAIN
from tests.test_chart_add import BOX, CHART, COLORS, STYLE, _parts
from tests.test_pivot_refresh import CAPTURES, _rows

KEPT = Path(__file__).parent / "files" / "xlcraft" / "chart_copy_base.xlsx"
_ANCHOR = re.compile(r"<xdr:(\w+)Anchor\b.*?</xdr:\1Anchor>", re.S)
_RANDOM = re.compile(r'(<a16:creationId\b[^>]*?\bid=")[^"]*|(\br:id=")[^"]*')
_TAIL = re.compile(rb'(uniqueId val="\{[0-9A-F]{8})-[^"]*')
# the base's cells, in points: 62 px columns on Windows (as Excel sized the copy), 15 pt rows
SIZES = {"windows": (46.5, 15.0), "mac": (53.0, 15.0)}


def _box(text: str) -> tuple[str, int, int, str]:
    """A block's sheet, its first row and column, and its range."""
    sheet, _, area = text.partition("!")
    cell = re.match(r"([A-Z]+)(\d+)", area)
    assert cell is not None
    column = 0
    for letter in cell[1]:
        column = column * 26 + ord(letter) - 64
    return sheet, int(cell[2]), column, area


def _pasted(data: bytes, act: str, block: str, to: str, platform: str = "windows"):  # type: ignore[no-untyped-def]
    source, row, column, area = _box(block)
    sheet, to_row, to_column, _ = _box(to)
    width, height = SIZES[platform]
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data), platform=platform) as package:
        target = package.sheet(sheet)
        made = getattr(target, {"copy": "copy_drawings", "cut": "move_drawings"}[act])(
            source, area, rows=to_row - row, columns=to_column - column,
            column_width=lambda *_: width, row_height=lambda *_: height)  # fmt: skip
        package.save_to(out)
    return _parts(out.getvalue()), made


def _frames(parts: dict[str, str], sheet: int) -> list[str]:
    """The anchors of a sheet's drawing, their random ids and relationships out."""
    rels = parts.get(f"xl/worksheets/_rels/sheet{sheet}.xml.rels", "")
    found = re.search(r"drawings/(drawing\d+)\.xml", rels)
    if found is None:
        return []
    return [
        _RANDOM.sub(r"\1\2", m[0]) for m in _ANCHOR.finditer(parts[f"xl/drawings/{found[1]}.xml"])
    ]


def _text(parts: dict[str, bytes]) -> dict[str, str]:
    return {n: d.decode() for n, d in parts.items() if n.endswith((".xml", ".rels"))}


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(chart_copy_edges.CASES))
def test_a_chart_goes_with_a_block_as_excel_pastes_it(monkeypatch, platform, case):
    folder = "windows" if platform == "windows" else ""
    rows = _rows(CAPTURES / folder / "chart_copy_edges.tsv", case)
    excel = {r[1]: r[2].replace("\\r\\n", "\r\n") for r in rows if r[0] in ("part", "chart")}
    monkeypatch.setattr(chart_copy_edges, "RESULT", [Path()])
    monkeypatch.setattr(chart_copy_edges.chart_template, "excel_part",
                        lambda _, part, __: STYLE if "style" in part else COLORS)  # fmt: skip
    base = chart_copy_edges.base(case)
    _, act, block, to = chart_copy_edges.CASES[case]
    parts, made = _pasted(base, act, block, to, platform)
    ours = _text(parts)
    for sheet in (1, 2):
        assert _frames(ours, sheet) == _frames(excel, sheet)

    def held(names: object) -> list[int]:
        """How many charts, styles, colors and drawings there are."""
        return [sum(1 for n in names if re.fullmatch(rf"xl/\w+/{k}\d+\.xml", n))  # type: ignore[attr-defined]
                for k in ("chart", "style", "colors", "drawing")]  # fmt: skip

    assert held(parts) == held([r[1] for r in rows if r[0] == "name"])
    before = _parts(base)
    for source, copy in made.items():  # as stored, the series' ids aside
        assert _TAIL.sub(rb"\1", parts[copy]) == _TAIL.sub(rb"\1", before[source])
        assert parts[copy] != before[source]
        assert (source in parts) == (act == "copy")


_CASES = {
    "copy_both": ("copy", "Data!A1:M18", "Data!A60"),
    "copy_chart": ("copy", "Data!E1:M18", "Data!P1"),
    "copy_corner": ("copy", "Data!E1:G6", "Data!P1"),
    "copy_both_across": ("copy", "Data!A1:M18", "Other!P30"),
    "copy_chart_across": ("copy", "Data!E1:M18", "Other!P30"),
    "copy_far_across": ("copy", "Data!E19:M36", "Other!P30"),
    "copy_data": ("copy", "Data!A1:C8", "Data!A60"),
    "cut_both_across": ("cut", "Data!A1:M18", "Other!P30"),
    "cut_chart_across": ("cut", "Data!E1:M18", "Other!P30"),
}  # fmt: skip


@pytest.mark.parametrize("name", ["chart_copy_mac.tsv", "windows/chart_copy.tsv"])
@pytest.mark.parametrize("case", list(_CASES))
def test_named_charts_keep_their_names_and_go_last(name, case):
    excel = {}
    for line in (CAPTURES / "xlcraft" / name).read_text("utf-8").split("\n"):
        row = line.split("\t")
        if row[0] == case and row[1] == "part":
            excel[row[2]] = row[3]
    parts, made = _pasted(KEPT.read_bytes(), *_CASES[case])

    def shown(frames: list[str]) -> list[tuple[object, ...]]:
        return [(re.findall(r'cNvPr id="(\d+)" name="([^"]*)"', f),
                 re.findall(r"<xdr:(col|colOff|row|rowOff)>(\d+)", f), "graphicFrameLocks/" in f)
                for f in frames]  # fmt: skip

    for sheet in (1, 2):
        assert shown(_frames(_text(parts), sheet)) == shown(_frames(excel, sheet))
    assert len(made) == (case not in ("copy_corner", "copy_data"))


def _chart_on(sheet: str, anchor: xlio.Anchor, **given: object) -> bytes:
    out = io.BytesIO()
    with xlio.edit.open(PLAIN) as package:
        box = xlio.edit.DrawingBox(anchor, 0, 0, 0, 0)
        package.sheet(sheet).add_chart(CHART, box=box, **given)
        package.save_to(out)
    return out.getvalue()


def test_a_copy_s_references_move_on_their_own():
    data = _chart_on("One", BOX.anchor)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        made = package.sheet("Two").move_drawings("One", "A1:Z40", rows=0, columns=0)
        with xlio.open(io.BytesIO(data)) as book:
            (chart,) = book["One"].charts
        for ref in chart.references:
            package.chart(made[chart.part]).set_reference(ref.where, "Two!$A$1")
        package.save_to(out)
    with xlio.open(out) as book:
        assert not book["One"].charts
        (moved,) = book["Two"].charts
        assert {r.text for r in moved.references} == {"Two!$A$1"}


def test_a_size_needed_and_not_given_or_a_move_not_recorded_changes_nothing():
    one_cell = xlio.Anchor("oneCell", from_=BOX.anchor.from_, ext=(3_000_000, 2_000_000))
    drawings = Path(__file__).parent / "files" / "excel" / "drawings.xlsx"
    with xlio.edit.open(io.BytesIO(_chart_on("One", one_cell))) as package:
        with pytest.raises(ValueError, match="row_height"):
            package.sheet("Two").copy_drawings("One", "A1:Z40", rows=0, columns=0)
        with pytest.raises(ValueError, match="move their anchors"):
            package.sheet("One").move_drawings("One", "A1:Z40", rows=1, columns=0)
    with (xlio.edit.open(drawings) as package,
          pytest.raises(ValueError, match="picture or shape")):  # fmt: skip
        package.book.create_sheet("Other").move_drawings("Drawings", "A1:Z90", rows=0, columns=0)
