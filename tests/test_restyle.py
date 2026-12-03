"""Cell formats written as Excel writes them (capture ``style_apply``, Excel for Mac).

Each captured case applies formats to cells of ``tests/files/excel/style_base.xlsx`` in Excel and
saves it. Here the same changes go through ``xlio._restyle.restyle`` on the same file, and the
result must match Excel's saved copy record for record: every ``numFmt``, ``font``, ``fill``,
``border`` and cell format ``xf`` as written, each list's ``count``, and each touched cell's
``s``. One difference is expected: when a change leaves a cell format unused (case ``restyle``),
Excel drops it at its save and renumbers the rest, while ``restyle`` keeps it, so as not to
rewrite every sheet; with unused cell formats dropped from both, the two agree. Every other part
of the package is stored as it was, and the sheet differs only in the touched cells' ``s``
and the ``spans`` hints of their rows, dropped as ``patch`` drops them.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")
from capture.style_apply import CASES, COLUMNS, records

from tests.test_preserve import raw
from xlio._restyle import StyleChange, restyle

CAPTURE = Path(__file__).parent / "captures" / "style_apply.tsv"
BASE = Path(__file__).parent / "files" / "excel" / "style_base.xlsx"
RED = "FF0000"
CHANGES: dict[str, dict[tuple[int, int], StyleChange]] = {
    "numfmt new": {(2, 2): StyleChange(number_format="0.000")},
    "numfmt twice": {(2, 2): StyleChange(number_format="0.000"),
                     (3, 2): StyleChange(number_format="0.000")},
    "numfmt builtin": {(2, 2): StyleChange(number_format="0.00%")},
    "numfmt existing": {(2, 2): StyleChange(number_format="#,##0.0")},
    "bold": {(2, 2): StyleChange(bold=True)},
    "font color size": {(2, 2): StyleChange(color=RED, size=14)},
    "fill red": {(2, 2): StyleChange(fill=RED)},
    "fill existing": {(2, 2): StyleChange(fill="FFFF00")},
    "border bottom": {(2, 2): StyleChange(borders={"bottom": "thin"})},
    "align center": {(2, 2): StyleChange(horizontal="center")},
    "unlocked": {(2, 2): StyleChange(locked=False)},
    "combined": {(2, 2): StyleChange(bold=True, fill=RED, number_format="0.000")},
    "two cells": {(2, 2): StyleChange(bold=True), (3, 3): StyleChange(bold=True)},
    "restyle": {(2, 1): StyleChange(fill=RED)},
}  # fmt: skip


def captured() -> dict[str, list[list[str]]]:
    lines = [line.split("\t") for line in CAPTURE.read_text(encoding="utf-8").splitlines()]
    header = next(line for line in lines if line[0] == "case")
    assert header == COLUMNS
    out: dict[str, list[list[str]]] = {}
    for row in lines[lines.index(header) + 1 :]:
        out.setdefault(row[0], []).append(row[1:])
    return out


def compact(rows: list[list[str]], used: set[int]) -> list[list[str]]:
    """The rows with the cell formats no cell uses dropped and the rest renumbered."""
    keep = sorted(used | {0})
    remap = {old: new for new, old in enumerate(keep)}
    out = []
    for kind, index, xml in rows:
        if kind == "xf":
            if int(index) not in remap:
                continue
            index = str(remap[int(index)])
        elif kind == "count" and index == "cellXfs":
            xml = str(len(keep))
        elif kind == "cell" and xml not in ("", "absent"):
            xml = str(remap[int(xml)])
        out.append([kind, index, xml])
    return out


def used_formats(data: bytes) -> set[int]:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    return {int(s) for s in re.findall(r'<c [^>]*?\bs="(\d+)"', sheet)}


def test_every_case_was_captured():
    assert set(captured()) == set(CASES)
    assert set(CHANGES) == set(CASES) - {"base"}


@pytest.mark.parametrize("case", list(CHANGES))
def test_restyle_writes_what_excel_writes(case, tmp_path):
    excel = captured()[case]
    out = tmp_path / "out.xlsx"
    assert restyle(BASE, out, {"Data": CHANGES[case]}) == len(CHANGES[case])
    ours = records(out.read_bytes())
    if case == "restyle":
        # Ours keeps A2's old format (xf 2, now unused) and appends the new one; Excel dropped it.
        old_xf = next(r for r in records(BASE.read_bytes()) if r[:2] == ["xf", "2"])
        assert old_xf in ours
        assert ["cell", "A2", "4"] in ours
        assert compact(ours, used_formats(out.read_bytes())) == excel
    else:
        assert ours == excel
    with zipfile.ZipFile(BASE) as a, zipfile.ZipFile(out) as b:
        after = {i.filename: i for i in b.infolist()}
        assert list(after) == a.namelist()
        for info in a.infolist():
            if info.filename not in ("xl/styles.xml", "xl/worksheets/sheet1.xml"):
                assert raw(BASE, info) == raw(out, after[info.filename]), info.filename
        # The touched cells' s, and the spans hints of their rows (dropped, as patch drops them).
        rows = {r for r, _ in CHANGES[case]}

        def plain(xml: str) -> str:
            xml = re.sub(r'(<c r="[A-Z]+\d+")( s="\d+")?', r"\1", xml)
            return re.sub(r'(<row r="(\d+)")( spans="[^"]*")?',
                          lambda m: m[1] if int(m[2]) in rows else m[0], xml)  # fmt: skip

        old = plain(a.read("xl/worksheets/sheet1.xml").decode())
        assert plain(b.read("xl/worksheets/sheet1.xml").decode()) == old


def test_a_number_format_list_is_made_where_the_part_has_none():
    from xlio._restyle import StylesEdit

    with zipfile.ZipFile(BASE) as z:
        styles = z.read("xl/styles.xml")
    without = re.sub(rb"<numFmts\b.*?</numFmts>", b"", styles, flags=re.S)
    edit = StylesEdit(without)
    assert edit.number_format_id("0.000") == 164
    assert edit.number_format_id("0.000") == 164  # reused
    data = edit.data()
    assert b'<numFmts count="1"><numFmt numFmtId="164" formatCode="0.000"/></numFmts><fonts' in data
    assert data.replace(b'<numFmts count="1"><numFmt numFmtId="164" formatCode="0.000"/></numFmts>',
                        b"") == without  # fmt: skip


def test_a_cell_the_sheet_lacks_is_added_with_its_format(tmp_path):
    import xlio

    out = tmp_path / "out.xlsx"
    assert restyle(BASE, out, {"Data": {(10, 4): StyleChange(bold=True)}}) == 1
    with xlio.open(out) as wb:
        (cell,) = [c for c in wb["Data"].cells() if (c.row, c.column) == (10, 4)]
        assert (cell.value, cell.style) == (None, 2)  # the bold format the base holds


WINDOWS = Path(__file__).parent / "captures" / "windows" / "style_apply.tsv"


def _changes(rows: list[list[str]], base: list[list[str]]) -> dict[tuple[str, str], str]:
    was = {(k, i): x for k, i, x in base}
    return {(k, i): x for k, i, x in rows if was.get((k, i)) != x}


def test_excel_for_windows_changes_what_excel_for_mac_changes():
    """Each case changes the same records from each platform's saved base (job ``format``)."""
    from capture.style_apply import WINDOWS_CASES

    lines = [line.split("\t") for line in WINDOWS.read_text(encoding="utf-8").splitlines()]
    header = lines.index(COLUMNS)
    windows: dict[str, list[list[str]]] = {}
    for row in lines[header + 1 :]:
        windows.setdefault(row[0], []).append(row[1:])
    mac = captured()
    assert set(windows) == set(WINDOWS_CASES) == set(CASES)
    assert windows["base"] == mac["base"]
    for case in CHANGES:
        assert _changes(windows[case], windows["base"]) == _changes(mac[case], mac["base"]), case
