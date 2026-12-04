"""Row and column layout and merges written as Excel writes them (capture ``layout_apply``).

Each captured case applies a change to ``tests/files/excel/style_base.xlsx`` in Excel for Mac and
saves it. Here the same change goes through ``xlio._layout.relayout`` on the same file, and the
result must match Excel's saved copy record for record: ``sheetFormatPr``, ``cols``, every row's
start tag, every cell of A1:E6, ``mergeCells`` and the ``styles.xml`` records and counts. The
differences expected, each checked here:

- A row whose cells change loses its ``spans`` hint, as ``patch`` drops it; Excel rewrites it.
- A row added, empty, carries no ``spans`` (an optional hint); its ``x14ac:dyDescent`` is the
  sheet's, as Excel's.
- A row whose height is fitted keeps its ``x14ac:dyDescent``; Excel sets it from the new font.
- A cell format no cell uses any more is kept (cases ``row style`` and ``merge unmerge``); Excel
  drops it at its save and renumbers the rest. With unused formats dropped from ours, the two
  agree.

Every other part of the package is stored as it was.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it
from capture.layout_apply import CASES, COLUMNS, records

from tests.test_preserve import raw
from xlio._layout import ColumnChange, RowChange, SheetChange, relayout
from xlio._restyle import StyleChange
from xlio._write import with_attrs

CAPTURE = Path(__file__).parent / "captures" / "layout_apply.tsv"
BASE = Path(__file__).parent / "files" / "excel" / "style_base.xlsx"
BOLD = StyleChange(bold=True)
# Stored widths: characters plus 0.83203125, the padding of this file's Calibri 11 (Excel for Mac).
CHANGES: dict[str, list[SheetChange]] = {
    "col style": [SheetChange(columns={(2, 2): ColumnChange(format=BOLD)})],
    "col style empty": [SheetChange(columns={(5, 5): ColumnChange(format=BOLD)})],
    "row style": [SheetChange(rows={3: RowChange(format=BOLD)})],
    "row style empty": [SheetChange(rows={6: RowChange(format=BOLD)})],
    "col width": [SheetChange(columns={(2, 2): ColumnChange(width=20.83203125)})],
    "col width two": [SheetChange(columns={(4, 5): ColumnChange(width=15.83203125)})],
    "col hidden": [SheetChange(columns={(3, 3): ColumnChange(hidden=True)})],
    "col width zero": [SheetChange(columns={(3, 3): ColumnChange(width=0)})],
    "row height": [SheetChange(rows={3: RowChange(height=30)})],
    "row hidden": [SheetChange(rows={4: RowChange(hidden=True)})],
    "row height zero": [SheetChange(rows={4: RowChange(height=0)})],
    # The fitted height (31 points for Calibri 24) comes from the caller.
    "row fit": [SheetChange(cells={(3, 2): StyleChange(size=24)},
                            rows={3: RowChange(height=31, custom_height=False)})],
    "merge": [SheetChange(merge=["B2:C3"])],
    "merge unmerge": [SheetChange(merge=["B2:C3"]), SheetChange(unmerge=["B2:C3"])],
}  # fmt: skip
EDITED_ROWS = {"col style": {2, 3, 4}, "row style": {3}, "row fit": {3}, "merge": {2, 3},
               "merge unmerge": {2, 3}}  # fmt: skip
COMPACTED = {"row style", "merge unmerge"}


def captured() -> dict[str, list[list[str]]]:
    lines = [line.split("\t") for line in CAPTURE.read_text(encoding="utf-8").splitlines()]
    header = next(line for line in lines if line[0] == "case")
    assert header == COLUMNS
    out: dict[str, list[list[str]]] = {}
    for row in lines[lines.index(header) + 1 :]:
        out.setdefault(row[0], []).append(row[1:])
    return out


def expected(case: str, excel: list[list[str]]) -> list[list[str]]:
    """Excel's records with the expected differences made (see the module's docstring)."""
    out = []
    for kind, index, xml in excel:
        if kind == "row" and int(index) in EDITED_ROWS.get(case, ()):
            xml = re.sub(r' spans="[^"]*"', "", xml)
        if case == "row style empty" and kind == "row" and index == "6":
            xml = re.sub(r' spans="[^"]*"', "", xml)
        if case == "row fit" and kind == "row" and index == "3":
            xml = xml.replace('x14ac:dyDescent="0.35"', 'x14ac:dyDescent="0.2"')
        out.append([kind, index, xml])
    return out


def renumbered(rows: list[list[str]], used: set[int]) -> list[list[str]]:
    """``rows`` with the cell formats no cell uses dropped and the rest renumbered."""
    keep = sorted(used | {0})
    remap = {old: new for new, old in enumerate(keep)}

    def s(m: re.Match[str]) -> str:
        new = remap[int(m[1])]
        return f' s="{new}"' if new else ""

    out = []
    for kind, index, xml in rows:
        if kind == "xf":
            if int(index) not in remap:
                continue
            index = str(remap[int(index)])
        elif kind == "count" and index == "cellXfs":
            xml = str(len(keep))
        elif kind in ("cell", "row"):
            xml = re.sub(r' s="(\d+)"', s, xml)
        out.append([kind, index, xml])
    return out


def used_formats(data: bytes) -> set[int]:
    """The cell formats the sheet's cells, rows and columns use."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    return {int(s) for s in re.findall(r'<(?:c|row|col) [^>]*?\b(?:s|style)="(\d+)"', sheet)}


def test_every_case_was_captured():
    assert set(captured()) == set(CASES)
    assert set(CHANGES) == set(CASES) - {"base"}


@pytest.mark.parametrize("case", list(CHANGES))
def test_relayout_writes_what_excel_writes(case, tmp_path):
    excel = expected(case, captured()[case])
    source = BASE
    for k, change in enumerate(CHANGES[case]):
        out = tmp_path / f"out{k}.xlsx"
        relayout(source, out, {"Data": change})
        source = out
    ours = records(source.read_bytes())
    if case in COMPACTED:
        assert ours != excel
        ours = renumbered(ours, used_formats(source.read_bytes()))
    assert ours == excel
    with zipfile.ZipFile(BASE) as a, zipfile.ZipFile(source) as b:
        after = {i.filename: i for i in b.infolist()}
        assert list(after) == a.namelist()
        for info in a.infolist():
            if info.filename not in ("xl/styles.xml", "xl/worksheets/sheet1.xml"):
                assert raw(BASE, info) == raw(source, after[info.filename]), info.filename


def test_a_case_that_changes_no_format_leaves_the_styles_as_stored(tmp_path):
    out = tmp_path / "out.xlsx"
    relayout(BASE, out, {"Data": SheetChange(rows={3: RowChange(height=30)})})
    with zipfile.ZipFile(BASE) as a, zipfile.ZipFile(out) as b:
        assert a.read("xl/styles.xml") == b.read("xl/styles.xml")
        old, new = (z.read("xl/worksheets/sheet1.xml") for z in (a, b))
        was = b'<row r="3" spans="1:3" x14ac'
        assert new == old.replace(was, b'<row r="3" spans="1:3" ht="30" customHeight="1" x14ac')


# The pieces, on sheets built here -------------------------------------------------------------


def sheet_with(head: str = "", tail: str = "", rows: str = "") -> bytes:
    return (
        '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
        '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
        f'<sheetFormatPr defaultRowHeight="15"/>{head}<sheetData>{rows}</sheetData>{tail}'
        "</worksheet>"
    ).encode()


def with_sheet(tmp_path: Path, sheet: bytes) -> Path:
    path = tmp_path / "in.xlsx"
    with zipfile.ZipFile(BASE) as z, zipfile.ZipFile(path, "w") as out:
        for info in z.infolist():
            data = sheet if info.filename == "xl/worksheets/sheet1.xml" else z.read(info)
            out.writestr(info, data)
    return path


def sheet_after(tmp_path: Path, sheet: bytes, change: SheetChange) -> str:
    out = tmp_path / "out.xlsx"
    relayout(with_sheet(tmp_path, sheet), out, {"Data": change})
    with zipfile.ZipFile(out) as z:
        return z.read("xl/worksheets/sheet1.xml").decode()


def test_a_change_to_part_of_a_col_range_splits_it(tmp_path):
    head = ('<cols><col min="1" max="5" width="12" customWidth="1"/>'
            '<col min="7" max="7" width="3"/></cols>')  # fmt: skip
    got = sheet_after(tmp_path, sheet_with(head), SheetChange(
        columns={(3, 3): ColumnChange(width=20.5), (6, 6): ColumnChange(hidden=True)},
        default_width=9.5))  # fmt: skip
    cols = re.search(r"<cols>.*</cols>", got)
    assert cols is not None
    assert cols[0] == (
        '<cols><col min="1" max="2" width="12" customWidth="1"/>'
        '<col min="3" max="3" width="20.5" customWidth="1"/>'
        '<col min="4" max="5" width="12" customWidth="1"/>'
        '<col min="6" max="6" width="0" hidden="1" customWidth="1"/>'
        '<col min="7" max="7" width="3"/></cols>'
    )


def test_a_hidden_column_with_a_width_of_its_own_keeps_it(tmp_path):
    head = '<cols><col min="2" max="2" width="30" customWidth="1"/></cols>'
    got = sheet_after(tmp_path, sheet_with(head),
                      SheetChange(columns={(2, 2): ColumnChange(hidden=True)}))  # fmt: skip
    assert '<col min="2" max="2" width="30" hidden="1" customWidth="1"/>' in got


def test_changed_neighbors_alike_share_a_col(tmp_path):
    change = SheetChange(columns={(2, 2): ColumnChange(width=15), (3, 4): ColumnChange(width=15)},
                         default_width=8.83203125)  # fmt: skip
    got = sheet_after(tmp_path, sheet_with(), change)
    assert '<cols><col min="2" max="4" width="15" customWidth="1"/></cols><sheetData>' in got


def test_a_format_on_a_column_needs_a_default_width(tmp_path):
    with pytest.raises(ValueError, match="default_width"):
        sheet_after(
            tmp_path, sheet_with(), SheetChange(columns={(2, 2): ColumnChange(format=BOLD)})
        )
    got = sheet_after(tmp_path, sheet_with(), SheetChange(
        columns={(2, 2): ColumnChange(format=BOLD)}, default_width=8.43))  # fmt: skip
    assert '<col min="2" max="2" width="8.43" style="2"/>' in got


def test_merges_join_those_written_and_go_where_the_schema_puts_them(tmp_path):
    tail = '<mergeCells count="1"><mergeCell ref="A1:A2"/></mergeCells><pageMargins left="1"/>'
    got = sheet_after(tmp_path, sheet_with(tail=tail), SheetChange(merge=["C3:D3"]))
    assert ('<mergeCells count="2"><mergeCell ref="A1:A2"/><mergeCell ref="C3:D3"/></mergeCells>'
            '<pageMargins left="1"/>') in got  # fmt: skip
    # Absent cells of the range are added with the merge's format.
    assert '<row r="3"><c r="C3" s="4"/><c r="D3" s="4"/></row>' in got
    got = sheet_after(tmp_path, sheet_with(), SheetChange(merge=["A1:B1"]))
    assert got.endswith(
        '</sheetData><mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells></worksheet>'
    )


def test_undoing_the_last_merge_removes_mergecells(tmp_path):
    tail = '<mergeCells count="1"><mergeCell ref="A1:B1"/></mergeCells><pageMargins left="1"/>'
    rows = '<row r="1"><c r="A1"><v>1</v></c><c r="B1" s="1"/></row>'
    got = sheet_after(tmp_path, sheet_with(tail=tail, rows=rows), SheetChange(unmerge=["A1:B1"]))
    assert "</sheetData><pageMargins" in got
    assert '<c r="B1" s="1"/>' in got  # a covered cell with a format of its own is kept


def test_a_merge_empties_the_covered_cells_and_drops_the_calculation_chain(tmp_path):
    rows = '<row r="1"><c r="A1"><v>1</v></c><c r="B1"><f>A1*2</f><v>2</v></c></row>'
    out = tmp_path / "out.xlsx"
    relayout(
        with_sheet(tmp_path, sheet_with(rows=rows)), out, {"Data": SheetChange(merge=["A1:B1"])}
    )
    with zipfile.ZipFile(out) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        assert '<c r="A1" s="4"><v>1</v></c><c r="B1" s="4"/>' in sheet
        assert not any("calcChain" in n for n in z.namelist())


@pytest.mark.parametrize(("change", "message"), [
    (SheetChange(merge=["B2:B2"]), "more than one cell"),
    (SheetChange(merge=["B2:C3", "C3:D4"]), "overlap"),
    (SheetChange(unmerge=["B2:C3"]), "not a merged range"),
    (SheetChange(merge=["B2"]), "not a range"),
])  # fmt: skip
def test_refused(change, message, tmp_path):
    with pytest.raises(ValueError, match=message):
        relayout(BASE, tmp_path / "out.xlsx", {"Data": change})


def test_a_merge_over_an_array_formula_is_refused(tmp_path):
    rows = '<row r="1"><c r="A1"><f t="array" ref="A1:A2">B1:B2</f><v>0</v></c></row>'
    with pytest.raises(ValueError, match="array"):
        sheet_after(tmp_path, sheet_with(rows=rows), SheetChange(merge=["A1:B1"]))


def test_a_row_the_sheet_lacks_is_added_with_its_attributes(tmp_path):
    rows = '<row r="2"><c r="A2"><v>1</v></c></row>'
    got = sheet_after(tmp_path, sheet_with(rows=rows), SheetChange(
        rows={1: RowChange(height=20), 9: RowChange(hidden=True)}))  # fmt: skip
    assert ('<sheetData><row r="1" ht="20" customHeight="1"/><row r="2"><c r="A2"><v>1</v></c>'
            '</row><row r="9" hidden="1"/></sheetData>') in got  # fmt: skip


def test_a_fitted_height_replaces_a_custom_one(tmp_path):
    rows = '<row r="1" ht="40" customHeight="1"><c r="A1"><v>1</v></c></row>'
    fitted = RowChange(height=18.75, custom_height=False)
    got = sheet_after(tmp_path, sheet_with(rows=rows), SheetChange(rows={1: fitted}))
    assert '<row r="1" ht="18.75"><c r="A1">' in got


def test_attributes_go_in_the_schema_order():
    tag = b'<row r="3" spans="1:3" x14ac:dyDescent="0.2">'
    assert with_attrs(tag, {"customHeight": "1", "ht": "30", "hidden": "1"}) == (
        b'<row r="3" spans="1:3" ht="30" hidden="1" customHeight="1" x14ac:dyDescent="0.2">'
    )
    assert with_attrs(b'<row r="3" ht="30" customHeight="1"/>', {"customHeight": None}) == (
        b'<row r="3" ht="30"/>'
    )


# Windows (job beside tests/captures/windows/layout_apply.tsv): widths and heights only -------

WINDOWS = Path(__file__).parent / "captures" / "windows" / "layout_apply.tsv"
# The same changes with Windows' stored widths: characters plus 0.7109375 for Calibri 11.
WINDOWS_CHANGES: dict[str, SheetChange] = {
    "col width": SheetChange(columns={(2, 2): ColumnChange(width=20.7109375)}),
    "col width two": SheetChange(columns={(4, 5): ColumnChange(width=15.7109375)}),
    "col width zero": SheetChange(columns={(3, 3): ColumnChange(width=0)}),
    "row height": SheetChange(rows={3: RowChange(height=30)}),
    "row height zero": SheetChange(rows={4: RowChange(height=0)}),
}


def windows() -> dict[str, dict[tuple[str, str], str]]:
    lines = [line.split("\t") for line in WINDOWS.read_text(encoding="utf-8").splitlines()]
    header = lines.index(COLUMNS)
    out: dict[str, dict[tuple[str, str], str]] = {}
    for case, kind, index, xml in lines[header + 1 :]:
        out.setdefault(case, {})[kind, index] = xml
    return out


def changed(case: dict[tuple[str, str], str], base: dict[tuple[str, str], str]) -> dict:
    return {k: v for k, v in case.items() if base.get(k) != v and k[0] != "set_size"}


def test_every_windows_case_is_paired():
    from capture.layout_apply import WINDOWS_CASES

    assert set(windows()) == set(WINDOWS_CASES) == set(WINDOWS_CHANGES) | {"base"}


@pytest.mark.parametrize("case", list(WINDOWS_CHANGES))
def test_relayout_changes_what_excel_for_windows_changes(case, tmp_path):
    """Each case's records that differ from Windows' saved base are those ``relayout`` writes."""
    win = windows()
    out = tmp_path / "out.xlsx"
    relayout(BASE, out, {"Data": WINDOWS_CHANGES[case]})
    base = {(k, i): x for k, i, x in records(BASE.read_bytes())}
    ours = {(k, i): x for k, i, x in records(out.read_bytes())}
    theirs = changed(win[case], win["base"])  # Calibri 11's descent: 0.25 on Windows, 0.2 on Mac
    theirs = {k: v.replace('dyDescent="0.25"', 'dyDescent="0.2"') for k, v in theirs.items()}
    assert changed(ours, base) == theirs


def test_windows_and_mac_write_the_same_layout_but_the_width_padding():
    win, mac = windows(), {c: {(k, i): x for k, i, x in rows} for c, rows in captured().items()}
    for case in WINDOWS_CHANGES:
        w, m = changed(win[case], win["base"]), changed(mac[case], mac["base"])
        assert set(w) == set(m), case
        for key in w:
            a, b = w[key], m[key]
            if key[0] == "row":  # Windows writes Calibri 11's descent as 0.25, the Mac 0.2
                a = a.replace('dyDescent="0.25"', 'dyDescent="0.2"')
            assert a.replace(".7109375", ".83203125") == b, (case, key)


# Windows, second job (beside tests/captures/windows/layout_ops.tsv): whole-line formats, hiding,
# merges --------------------------------------------------------------------------------------

OPS = Path(__file__).parent / "captures" / "windows" / "layout_ops.tsv"


def test_windows_and_mac_change_the_same_records_for_lines_hiding_and_merges():
    """Each case changes Windows' saved base as it changes the Mac's: those ``relayout`` writes.

    Two values differ by platform, and only them: Calibri 11's descent (0.25 on Windows, 0.2 on
    the Mac) and the width a new ``<col>`` takes, each platform's saved ``defaultColWidth``.
    """
    from capture.layout_apply import OPS_CASES

    lines = [line.split("\t") for line in OPS.read_text(encoding="utf-8").splitlines()]
    header = lines.index(COLUMNS)
    win: dict[str, dict[tuple[str, str], str]] = {}
    for case, kind, index, xml in lines[header + 1 :]:
        win.setdefault(case, {})[kind, index] = xml
    mac = {c: {(k, i): x for k, i, x in rows} for c, rows in captured().items()}
    assert set(win) == set(OPS_CASES)
    for case in set(OPS_CASES) - {"base"}:
        w = {
            k: v.replace('dyDescent="0.25"', 'dyDescent="0.2"').replace(
                'width="8.85546875"', 'width="8.83203125"'
            )
            for k, v in changed(win[case], win["base"]).items()
        }
        assert w == changed(mac[case], mac["base"]), case
