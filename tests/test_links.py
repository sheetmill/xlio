"""Hyperlinks set on a range by the private writer (``xlio._links``), as Excel saves them.

The note_anchor capture's Mac link case (``tests/captures/note_anchor.tsv``) holds the link
Excel writes for ``https://example.com/a`` on A1: ``ref``, ``r:id``, ``display``, ``xr:uid``; the
writer gives the same, the display and the id as the caller gives them.
"""

from __future__ import annotations

import re
import zipfile
from contextlib import ExitStack
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")
from capture import clear_ops, note_anchor

import xlio
from xlio._book import Book
from xlio._edit import PackageEdit
from xlio._links import LinkStep, _element, prepare
from xlio._write import Layout, apply


def _set_links(base: Path, out: Path, steps: list[LinkStep]) -> None:
    with Book(base, None) as book, ExitStack() as stack:
        edit = PackageEdit(book.package)
        part = book.sheet("Data").part
        with xlio.open(base) as wb:
            hooks, inserts = prepare(edit, wb["Data"], part, steps, declares_xr=False)
        layout = Layout(rows={}, elements=hooks, inserts=inserts)
        apply(
            book,
            edit,
            stack,
            {},
            edits={"Data": {}},
            layouts={"Data": layout},
            full_calc_on_load=None,
        )
        edit.save(out, base)


def _sheet(path: Path) -> str:
    with zipfile.ZipFile(path) as z:
        return z.read("xl/worksheets/sheet1.xml").decode()


def test_a_link_on_a_sheet_without_any(tmp_path):
    base, out = tmp_path / "plain.xlsx", tmp_path / "out.xlsx"
    note_anchor._plain(base)
    _set_links(
        base,
        out,
        [LinkStep((1, 1, 1, 1), target="https://example.com/a", display="https://example.com/a")],
    )
    sheet = _sheet(out)
    assert re.search(
        r'</sheetData><hyperlinks><hyperlink ref="A1" r:id="(rId\d+)" '
        r'display="https://example.com/a"/></hyperlinks><pageMargins',
        sheet,
    )
    with xlio.open(out) as wb:
        (link,) = wb["Data"].hyperlinks
        assert (link.ref, link.target) == ("A1", "https://example.com/a")
    excel = [
        line.split("\t")
        for line in (Path(__file__).parent / "captures" / "note_anchor.tsv")
        .read_text(encoding="utf-8")
        .splitlines()
        if line.startswith("link of range\tsheet")
    ]
    expected = re.sub(r' xr:uid="[^"]*"', "", excel[0][3])
    ours = re.search(r"<hyperlinks>.*</hyperlinks>", sheet)
    assert ours is not None
    assert re.sub(r'r:id="rId\d+"', 'r:id="rId1"', ours[0]) == expected


def test_a_link_replaces_those_it_touches_and_joins_the_rest(tmp_path):
    base, out = tmp_path / "links.xlsx", tmp_path / "out.xlsx"
    clear_ops._links(base)  # A1, A2 external; A3 internal; A4 external; B1:C2 external
    _set_links(
        base,
        out,
        [
            LinkStep((1, 1, 1, 1), location="Data!E5"),
            LinkStep((9, 9, 9, 9), target="https://example.com/z", tooltip="z"),
        ],
    )
    with xlio.open(out) as wb:
        links = {h.ref: (h.target, h.location, h.tooltip) for h in wb["Data"].hyperlinks}
    assert links["A1"] == (None, "Data!E5", None)
    assert links["I9"] == ("https://example.com/z", None, "z")
    assert set(links) == {"A1", "A2", "A3", "A4", "B1:C2", "I9"}
    with zipfile.ZipFile(out) as z:
        rels = z.read("xl/worksheets/_rels/sheet1.xml.rels").decode()
    assert rels.count("https://example.com/a") == 1  # A1's went with it; A2's stays
    assert "https://example.com/z" in rels


def test_a_link_needs_one_place():
    with pytest.raises(ValueError, match="target or a location"):
        prepare(None, None, "", [LinkStep((1, 1, 1, 1))], declares_xr=False)  # type: ignore[arg-type]


@pytest.mark.parametrize(
    ("case", "step", "rid"),
    [("link place", LinkStep((2, 2, 2, 2), location="Lists!A1", tooltip="back",
                             display="Lists!A1"), None),
     ("link range", LinkStep((2, 1, 3, 2), target="https://example.com/b",
                             display="https://example.com/b"), "rId1")],
)  # fmt: skip
def test_a_link_excel_adds(case, step, rid):
    """Capture ``add_ops`` (Windows): the link Excel adds, given the display it shows."""
    path = Path(__file__).parent / "captures" / "windows" / "add_ops.tsv"
    rows = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    excel = next(r[3] for r in rows if r[:3] == [case, "sheet", "hyperlinks 0"])
    ours = b"<hyperlinks>" + _element(b"", step, rid, True) + b"</hyperlinks>"
    uid = re.compile(r'xr:uid="\{[0-9A-F-]{36}\}"')
    assert uid.sub("", ours.decode()) == uid.sub("", excel)
