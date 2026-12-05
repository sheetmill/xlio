"""A range's hyperlinks, notes and conditional formats cleared through ``xlio.edit``, as Excel does.

Captures ``clear_ops`` and ``clear_cuts`` (Excel for Windows, the job format's ``clear``) clear
ranges of bases their scripts build; here ``Sheet.clear_hyperlinks``, ``clear_notes`` and
``clear_conditional_formats`` clear the same ranges of the same bases. ``clear_cuts`` is compared
whole (every ``sqref``, base and extension, in order). ``clear_ops`` is compared on what an edit
decides, since Excel's save writes every part again in its own form (relationship ids
renumbered, VML rewritten): the links left (cell and target), the notes left (cell and author),
the notes' boxes left (their cells), the threaded comments left, the conditional formats' ranges,
and which of the parts and elements are there. The style records are not compared: Excel's save
gives each rule its own ``dxf`` where XlsxWriter's bases share one.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it
from capture import clear_cuts, clear_ops

import xlio.edit
from xlio._clear import cut, parse_box

CAPTURES = Path(__file__).parent / "captures"
OPS = {"windows": CAPTURES / "windows" / "clear_ops.tsv", "mac": CAPTURES / "clear_ops.tsv"}
CUTS = {"windows": CAPTURES / "windows" / "clear_cuts.tsv", "mac": CAPTURES / "clear_cuts.tsv"}
THREADS = CAPTURES / "clear_threads.tsv"  # the Mac's, on the Windows save of "thread base"
WHAT = {"hyperlinks": "clear_hyperlinks", "notes": "clear_notes",
        "formats": "clear_conditional_formats"}  # fmt: skip


def table(path: Path) -> dict[str, list[list[str]]]:
    lines = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    out: dict[str, list[list[str]]] = {}
    for row in lines[lines.index(clear_ops.COLUMNS) + 1 :]:
        out.setdefault(row[0], []).append(row[1:])
    return out


def _clear(base: Path, out: Path, cleared: list[tuple[str, str]]) -> None:
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        for ref, what in cleared:
            box = parse_box(ref)
            assert box is not None
            getattr(sheet, WHAT[what])(*box)
        package.save(out)


def _cuts_cases() -> list[tuple[str, str]]:
    return [(platform, case) for platform, path in CUTS.items() if path.exists()
            for case, rows in table(path).items() if rows[0][0] != "refused"]  # fmt: skip


@pytest.mark.parametrize(("platform", "case"), _cuts_cases())
def test_conditional_formats_are_cut_as_excel_cuts_them(platform, case, tmp_path):
    kind, ranges, cleared = clear_cuts.CUTS[case]
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    clear_cuts.build(base, kind, ranges)
    _clear(base, out, [(r, "formats") for r in cleared])
    excel = table(CUTS[platform])[case]
    assert clear_cuts.records(out.read_bytes()) == excel


def summary(rows: list[list[str]]) -> dict[str, object]:
    """What an edit decides, from ``clear_ops.records``' rows (the module's docstring)."""
    got = {(kind, index): xml for kind, index, xml in rows}
    sheet = " ".join(x for (k, i), x in got.items() if k == "sheet")
    rels = dict(re.findall(r'Id="([^"]*)"[^>]*?Target="([^"]*)"', got["rels", ""]))
    links = []
    for m in re.finditer(r"<hyperlink\b[^>]*?/>", sheet):
        ref = re.search(r'\bref="([^"]*)"', m[0])
        rid = re.search(r'\br:id="([^"]*)"', m[0])
        loc = re.search(r'\blocation="([^"]*)"', m[0])
        links.append((ref[1] if ref else "", rels.get(rid[1]) if rid else None,
                      loc[1] if loc else None))  # fmt: skip
    comments = got["part", "comments"]
    authors = re.findall(r"<author>(.*?)</author>", comments)
    found = re.findall(r'<comment ref="([^"]*)" authorId="(\d+)"', comments)
    notes = [(ref, authors[int(a)] if int(a) < len(authors) else None) for ref, a in found]
    vml = got["part", "vmlDrawing"]
    boxes = sorted(re.findall(r"<x:Row>(\d+)</x:Row>\s*(?:\\r)?(?:\\n)?\s*<x:Column>(\d+)", vml))
    cfs = re.findall(r'<conditionalFormatting\b[^>]*?sqref="([^"]*)"', sheet)
    x14 = re.findall(r"<xm:sqref>([^<]*)</xm:sqref>", sheet)
    parts = got["parts", ""].split()
    return {
        "links": sorted(links),
        "notes": sorted(notes),
        "boxes": boxes,
        "z": re.findall(r"z-index:(-?\d+)", vml),
        "threads": re.findall(r'<threadedComment ref="([^"]*)"', got["part", "threadedComment"]),
        "cf": cfs,
        "x14": x14,
        "legacy": "<legacyDrawing" in sheet,
        "extension": "conditionalFormattings" in sheet,
        "parts": sorted(p for p in parts if re.search(r"comment|vml|threaded|persons|_rels/sh", p)),
    }


def _ops_cases() -> list[tuple[str, str]]:
    return [(platform, case) for platform, path in OPS.items() if path.exists()
            for case, rows in table(path).items()
            if case in clear_ops.CLEARS and rows[0][0] != "refused"]  # fmt: skip


def test_the_mac_cannot_clear_links_through_applescript():
    """Excel's AppleScript ``clear hyperlinks`` takes no range (-1708): links are Windows only."""
    if not OPS["mac"].exists():
        pytest.skip("no Mac capture")
    refused = {c for c, rows in table(OPS["mac"]).items() if rows[0][0] == "refused"}
    assert refused == {c for c in clear_ops.CLEARS if c.startswith("link ") and c != "link base"}


@pytest.mark.parametrize(("platform", "case"), _ops_cases())
def test_links_notes_and_formats_are_cleared_as_excel_clears_them(platform, case, tmp_path):
    out = tmp_path / "out.xlsx"
    base = clear_ops.bases(tmp_path)[case]
    cleared = clear_ops.CLEARS[case]
    _clear(base, out, [] if cleared is None else [cleared])
    excel = summary(table(OPS[platform])[case])
    ours = summary(clear_ops.records(out.read_bytes()))
    assert ours == excel


@pytest.mark.parametrize(("areas", "box", "visual", "after"), [
    (["A1:C3"], "B2", False, "A1:C1 A3:C3 A2 C2"),
    (["A1:A3", "C1:C3", "E1:E3"], "A2:E2", False, "A1 C1 E1 E3 C3 A3"),
    (["E1:E5"], "E2", True, "E3:E5 E1"),
    (["E1:E5"], "E2", False, "E1 E3:E5"),
    (["A1:C3"], "A1:C3", False, ""),
])  # fmt: skip
def test_the_cut(areas, box, visual, after):
    boxes = [parse_box(a) for a in areas]
    got = cut([b for b in boxes if b is not None], parse_box(box) or (0, 0, 0, 0), visual=visual)
    from xlio._clear import ref_of

    assert " ".join(ref_of(b) for b in got) == after


def test_a_range_without_any_changes_nothing(tmp_path):
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    clear_ops._links(base)
    with xlio.edit.open(base) as package:
        package.sheet("Data").clear_hyperlinks(10, 10, 12, 12)
        package.sheet("Data").clear_notes(1, 1, 5, 5)
        package.sheet("Data").clear_conditional_formats(1, 1, 5, 5)
        package.save(out)
    with zipfile.ZipFile(base) as a, zipfile.ZipFile(out) as b:
        assert a.namelist() == b.namelist()
        assert a.read("xl/worksheets/sheet1.xml") == b.read("xl/worksheets/sheet1.xml")
        assert io.BytesIO(a.read("xl/worksheets/_rels/sheet1.xml.rels")).read() == b.read(
            "xl/worksheets/_rels/sheet1.xml.rels"
        )


def test_a_range_off_the_grid_is_refused():
    with xlio.edit.open(clear_cuts_base()) as package, pytest.raises(ValueError, match="range"):
        package.sheet("Data").clear_notes(0, 1, 2, 2)


def clear_cuts_base() -> io.BytesIO:
    import tempfile

    with tempfile.TemporaryDirectory() as d:
        path = Path(d) / "b.xlsx"
        clear_cuts.build(path, "cell", "A1:C3")
        return io.BytesIO(path.read_bytes())


THREAD_BASE = Path(__file__).parent / "files" / "excel" / "clear_thread_base.xlsx"
THREAD_BOXES = {"thread one": (1, 1, 1, 1), "thread all": (1, 1, 2, 2)}


def _thread_cases() -> list[tuple[str, str]]:
    out = []
    if OPS["windows"].exists():
        out += [("windows", c) for c in THREAD_BOXES if c in table(OPS["windows"])]
    if THREADS.exists():
        out += [("mac", c) for c in THREAD_BOXES if c in table(THREADS)]
    return out


@pytest.mark.parametrize(("platform", "case"), _thread_cases())
def test_threads_are_cleared_with_their_notes(platform, case, tmp_path):
    """On the Windows save of ``thread base``: the Mac cleared that same file; Windows added the
    threads again in each case, so its notes' authors (``tc={id}``) differ and only their cells
    are compared."""
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(THREAD_BASE) as package:
        package.sheet("Data").clear_notes(*THREAD_BOXES[case])
        package.save(out)
    ours = summary(clear_ops.records(out.read_bytes()))
    excel = summary(table(OPS["windows"] if platform == "windows" else THREADS)[case])
    if platform == "windows":
        ours["notes"] = [ref for ref, _ in ours["notes"]]
        excel["notes"] = [ref for ref, _ in excel["notes"]]
    assert ours == excel
