"""Column spans, fitting and rows by format, as Excel writes them (capture ``col_spans``).

Each case of the Windows capture ``tests/captures/windows/col_spans.tsv`` changes
``tests/files/excel/spans_base.xlsx`` (one ``<col>`` over B:F) and saves it; here the same
change goes through ``xlio.edit``'s ``Sheet.set_columns`` and ``Sheet.set_rows`` on the same file,
and the records it changes must be Excel's, ``spans`` aside (``CAPTURING.md``, "Row hints are not
recomputed"). The Mac capture (``tests/captures/col_spans.tsv``) changes the same records, with
its own width padding and descents: those are masked. A row added for a larger font takes the
height and descent the caller gives, as Excel fits them (Calibri 24: 31.5 and 0.5 on Windows).
"""

from __future__ import annotations

import re
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it
from capture.col_spans import BASE, CASES, WINDOWS_CASES, records
from capture.layout_apply import COLUMNS

import xlio.edit
from xlio.edit import Change, ColumnChange, RowChange

WINDOWS = Path(__file__).parent / "captures" / "windows" / "col_spans.tsv"
MAC = Path(__file__).parent / "captures" / "col_spans.tsv"
BOLD = Change(bold=True)
COLUMN = {
    "split width": [((4, 4), ColumnChange(width=30.7109375))],
    "split hidden": [((4, 4), ColumnChange(hidden=True))],
    "split style": [((4, 4), ColumnChange(format=BOLD))],
    "set back": [
        ((4, 4), ColumnChange(width=30.7109375)),
        ((4, 4), ColumnChange(width=20.7109375)),
    ],
    "neighbor": [((7, 7), ColumnChange(width=20.7109375))],
    "fit": [((3, 3), ColumnChange(width=44.140625, best_fit=True))],  # the width Excel fitted
}
ROW = {
    "row font": (10, RowChange(height=31.5, custom_height=False, descent=0.5), Change(size=24)),
    "row font value": (
        11,
        RowChange(height=31.5, custom_height=False, descent=0.5),
        Change(size=24),
    ),
    "row hidden": (14, RowChange(hidden=True), None),
}


def table(path: Path) -> dict[str, dict[tuple[str, str], str]]:
    lines = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    out: dict[str, dict[tuple[str, str], str]] = {}
    for case, kind, index, xml in lines[lines.index(COLUMNS) + 1 :]:
        out.setdefault(case, {})[kind, index] = xml
    return out


def changed(case: dict[tuple[str, str], str], base: dict[tuple[str, str], str]) -> dict:
    return {k: re.sub(r' spans="[^"]*"', "", v) for k, v in case.items()
            if base.get(k) != v and k[0] != "count"}  # fmt: skip


def edited(tmp_path: Path, case: str) -> dict[tuple[str, str], str]:
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(BASE) as package:
        sheet = package.sheet("Data")
        for (first, last), change in COLUMN.get(case, []):
            sheet.set_columns(first, last, change)
        if case in ROW:
            row, change, cell = ROW[case]
            sheet.set_rows(row, row, change)
            if case == "row font value":
                sheet.set(row, 1, "x")
            if cell is not None:
                sheet.set_style(row, 1, package.styles.cell_format(0, cell))
        package.save(out)
    return {(k, i): x for k, i, x in records(out.read_bytes())}


def test_every_case_is_checked():
    assert set(table(WINDOWS)) == set(WINDOWS_CASES) == set(COLUMN) | set(ROW) | {"base"}
    assert set(table(MAC)) == set(CASES)


@pytest.mark.parametrize("case", [*COLUMN, *ROW])
def test_each_change_writes_what_excel_for_windows_writes(case, tmp_path):
    win = table(WINDOWS)
    base = {(k, i): x for k, i, x in records(BASE.read_bytes())}
    ours, theirs = changed(edited(tmp_path, case), base), changed(win[case], win["base"])
    assert ours == theirs


def test_the_mac_changes_the_same_records_but_its_widths_and_descent():
    def masked(rows: dict[tuple[str, str], str]) -> dict[tuple[str, str], str]:
        return {k: re.sub(r'(width|ht|x14ac:dyDescent)="[^"]*"', r'\1=""', v)
                for k, v in rows.items()}  # fmt: skip

    win, mac = table(WINDOWS), table(MAC)
    # "set back" and "neighbor" join only where the widths are equal: the Mac's 20 is not the
    # base's 20 once the Mac has measured it again (20.83203125 and 20.6640625)
    for case in set(WINDOWS_CASES) - {"base", "set back", "neighbor"}:
        w = masked({**changed(win[case], win["base"]), ("cols", ""): win[case]["cols", ""]})
        m = masked({**changed(mac[case], mac["base"]), ("cols", ""): mac[case]["cols", ""]})
        assert w == m, case


@pytest.mark.parametrize(
    ("merge", "unmerge"), [(["B2:C3"], []), (["B2:C3"], ["B2:C3"])], ids=["merge", "unmerge"]
)
def test_merges_through_the_sheet_are_relayout_s(merge, unmerge, tmp_path):
    """``Sheet.merge`` and ``unmerge`` write what ``relayout`` writes (capture ``layout_apply``)."""
    from capture.layout_apply import records as layout_records
    from capture.style_apply import BASE as STYLE_BASE

    from xlio._layout import SheetChange, relayout

    ours, theirs = tmp_path / "ours.xlsx", tmp_path / "theirs.xlsx"
    first = tmp_path / "first.xlsx"
    with xlio.edit.open(STYLE_BASE) as package:
        package.sheet("Data").merge(2, 2, 3, 3)
        package.save(first if unmerge else ours)
    if unmerge:
        with xlio.edit.open(first) as package:
            package.sheet("Data").unmerge(2, 2, 3, 3)
            package.save(ours)
        relayout(STYLE_BASE, first, {"Data": SheetChange(merge=merge)})
        relayout(first, theirs, {"Data": SheetChange(unmerge=unmerge)})
    else:
        relayout(STYLE_BASE, theirs, {"Data": SheetChange(merge=merge)})
    assert layout_records(ours.read_bytes()) == layout_records(theirs.read_bytes())


def _edits(path, steps, out):
    """Apply ``steps`` (callables taking the package) in one edit of ``path``, saved to ``out``."""
    with xlio.edit.open(path) as package:
        for step in steps:
            step(package)
        package.save(out)


def _sheet_records(data: bytes) -> list[list[str]]:
    from capture.layout_apply import records as layout_records

    return layout_records(data)


def _by_format(data: bytes) -> list[list[str]]:
    """The records with each ``s`` given as the cell format it names, and the formats sorted.

    The formats a layout change needs are made when the edit is written, so their numbers may
    come in another order than one edit per step gives them (``QUIRKS.md``).
    """
    # known deviation: Formats a merge needs are numbered when the edit is written
    rows = _sheet_records(data)
    xfs = {index: xml for kind, index, xml in rows if kind == "xf"}

    def named(m: re.Match[str]) -> str:
        return f" s=[{xfs[m[1]]}]"

    out = [[k, i, re.sub(r' s="(\d+)"', named, x)] for k, i, x in rows if k != "xf"]
    return out + [["xf", "", x] for x in sorted(xfs.values())]


def _bold_b2(package):
    sheet = package.sheet("Data")
    sheet.set_style(2, 2, package.styles.cell_format(3, Change(bold=True)))


def _merge(package):
    package.sheet("Data").merge(2, 2, 3, 3)


def _unmerge(package):
    package.sheet("Data").unmerge(2, 2, 3, 3)


def _text(row, column, text):
    return lambda package: package.sheet("Data").set(row, column, text)


@pytest.mark.parametrize(
    "steps",
    [
        [_merge, _unmerge],  # layout_apply's "merge unmerge": both before one save
        [_bold_b2, _merge],  # a format given the top-left cell, then the merge copies it
        [_text(3, 3, "gone"), _merge],  # a covered cell's value, emptied by the merge
        [_merge, _text(3, 3, "kept"), _bold_b2],  # changes after the merge are kept
        [_merge, _unmerge, _merge],
        [_bold_b2, _merge, _unmerge],
    ],
    ids=[
        "merge unmerge",
        "format merge",
        "value merge",
        "merge value format",
        "again",
        "format merge unmerge",
    ],
)
def test_one_edit_applies_its_steps_in_order(steps, tmp_path):
    """Merges, unmerges and cell changes in one edit write what one edit per step writes."""
    from capture.style_apply import BASE as STYLE_BASE

    ours = tmp_path / "ours.xlsx"
    _edits(STYLE_BASE, steps, ours)
    path = Path(STYLE_BASE)
    for k, step in enumerate(steps):
        path, previous = tmp_path / f"step{k}.xlsx", path
        _edits(previous, [step], path)
    assert _by_format(ours.read_bytes()) == _by_format(path.read_bytes())
    if _bold_b2 not in steps[steps.index(_merge) + 1 :]:  # no format made after a merge
        assert _sheet_records(ours.read_bytes()) == _sheet_records(path.read_bytes())


def test_a_stored_merge_undone_and_made_again_in_one_relayout(tmp_path):
    from capture.style_apply import BASE as STYLE_BASE

    from xlio._layout import MergeStep, SheetChange, relayout

    merged, ours, theirs = (tmp_path / n for n in ("merged.xlsx", "ours.xlsx", "theirs.xlsx"))
    relayout(STYLE_BASE, merged, {"Data": SheetChange(merge=["B2:C3"])})
    steps = [MergeStep("unmerge", "B2:C3"), MergeStep("merge", "B2:C4")]
    relayout(merged, ours, {"Data": SheetChange(steps=steps)})
    relayout(merged, tmp_path / "mid.xlsx", {"Data": SheetChange(unmerge=["B2:C3"])})
    relayout(tmp_path / "mid.xlsx", theirs, {"Data": SheetChange(merge=["B2:C4"])})
    assert _sheet_records(ours.read_bytes()) == _sheet_records(theirs.read_bytes())
    assert '<mergeCell ref="B2:C4"/>' in _sheet_records(ours.read_bytes())[2][2]
    with pytest.raises(ValueError, match="not a merged range"):
        relayout(merged, ours, {"Data": SheetChange(steps=[*steps, *steps])})


def test_what_the_sheet_refuses(tmp_path):
    with xlio.edit.open(BASE) as package:
        with pytest.raises(ValueError, match="range of columns"):
            package.sheet("Data").set_columns(3, 2, ColumnChange(width=10))
        with pytest.raises(ValueError, match="range of rows"):
            package.sheet("Data").set_rows(0, 1, RowChange(height=10))
        with pytest.raises(ValueError, match="range of cells"):
            package.sheet("Data").merge(3, 1, 2, 2)
        package.sheet("Data").merge(1, 1, 1, 1)
        with pytest.raises(ValueError, match="more than one cell"):
            package.save(tmp_path / "out.xlsx")


def test_a_descent_needs_the_namespace_declared(tmp_path):
    import xlsxwriter

    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    wb = xlsxwriter.Workbook(str(base))  # declares no x14ac
    wb.add_worksheet("Data").write_number(0, 0, 1)
    wb.close()
    with xlio.edit.open(base) as package:
        package.sheet("Data").set_rows(1, 1, RowChange(height=20, descent=0.5))
        package.sheet("Data").set_rows(3, 3, RowChange(height=20, descent=0.5))
        package.save(out)
    rows = [x for k, _, x in records(out.read_bytes()) if k == "row"]
    assert rows == [
        '<row r="1" spans="1:1" ht="20" customHeight="1">',
        '<row r="3" ht="20" customHeight="1"/>',
    ]
