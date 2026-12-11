"""Text written to the shared strings as Excel writes it (capture ``string_apply``, Excel for Mac).

Each captured case sets values in ``tests/files/excel/string_base.xlsx`` in Excel and saves it.
Here ``patch`` sets the same values in the same file, and the records must match Excel's: the
shared strings' ``count`` and ``uniqueCount``, each ``<si>`` in order, the cells as written and
the part's links. The differences expected, each checked here:

- A string no cell refers to any more is kept (cases ``overwrite last use`` and ``overwrite with
  new``); Excel drops it at its save and renumbers the later ones. With unreferenced entries
  dropped from ours, the two agree.
- A line break is written as given (LF); Excel writes CR LF, which XML reads back as LF. Excel
  also gives the cell a new cell format, which ``patch`` leaves out: it changes a cell's format
  only for a ``number_format`` given.
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture module builds its base with it
from capture.string_apply import CASES, COLUMNS, records

import xlio
from tests.test_preserve import raw

CAPTURE = Path(__file__).parent / "captures" / "string_apply.tsv"
BASE = Path(__file__).parent / "files" / "excel" / "string_base.xlsx"
CHANGES: dict[str, dict[tuple[int, int], object]] = {
    "new text": {(1, 2): "hello"},
    "new text twice": {(1, 2): "hello", (2, 2): "hello"},
    "existing text": {(1, 2): "alpha"},
    "existing other case": {(1, 2): "ALPHA"},
    "rich plain twin": {(1, 2): "boldplain"},
    "overwrite last use": {(6, 1): 5},
    "overwrite one of two": {(1, 1): 5},
    "overwrite with new": {(6, 1): "gamma"},
    "leading space": {(1, 2): " x"},
    "line break": {(1, 2): "a\nb"},
    "escaped characters": {(1, 2): "<a&b>"},
}
DROPPED = {"overwrite last use", "overwrite with new"}


def captured() -> dict[str, list[list[str]]]:
    lines = [line.split("\t") for line in CAPTURE.read_text(encoding="utf-8").splitlines()]
    header = lines.index(COLUMNS)
    out: dict[str, list[list[str]]] = {}
    for row in lines[header + 1 :]:
        out.setdefault(row[0], []).append(row[1:])
    return out


def drop_unreferenced(rows: list[list[str]]) -> list[list[str]]:
    """The records without the entries no cell refers to, the rest renumbered, as Excel saves."""
    refs = [re.search(r't="s"><v>(\d+)<', x) for k, _, x in rows if k == "cell"]
    used = sorted({int(m[1]) for m in refs if m})
    remap = {old: new for new, old in enumerate(used)}
    out = []
    for kind, index, xml in rows:
        if kind == "si":
            if int(index) not in remap:
                continue
            index = str(remap[int(index)])
        elif kind == "sst":
            xml = re.sub(r'uniqueCount="\d+"', f'uniqueCount="{len(used)}"', xml)
        elif kind == "cell":
            xml = re.sub(r'(t="s"><v>)(\d+)(<)', lambda m: f"{m[1]}{remap[int(m[2])]}{m[3]}", xml)
        out.append([kind, index, xml])
    return out


def test_every_case_was_captured():
    assert set(captured()) == set(CASES) == set(CHANGES) | {"base"}


@pytest.mark.parametrize("case", list(CHANGES))
def test_patch_writes_text_as_excel_writes_it(case, tmp_path):
    out = tmp_path / "out.xlsx"
    edits = {at: xlio.CellEdit(None, value) for at, value in CHANGES[case].items()}  # type: ignore[arg-type]
    xlio.patch(BASE, out, cells={"Data": edits}, full_calc_on_load=False)
    ours = records(out.read_bytes())
    excel = captured()[case]
    if case in DROPPED:
        assert ours != excel
        ours = drop_unreferenced(ours)
    if case == "line break":
        excel = [[k, i, x.replace("a\\r\\nb", "a\\nb").replace(' s="1"', "")] for k, i, x in excel]
    assert ours == excel
    with zipfile.ZipFile(BASE) as a, zipfile.ZipFile(out) as b:
        after = {i.filename: i for i in b.infolist()}
        assert list(after) == a.namelist()
        for info in a.infolist():
            if info.filename not in ("xl/sharedStrings.xml", "xl/worksheets/sheet1.xml"):
                assert raw(BASE, info) == raw(out, after[info.filename]), info.filename


def test_a_rich_entry_and_its_runs_stay_byte_for_byte(tmp_path):
    out = tmp_path / "out.xlsx"
    xlio.patch(BASE, out, cells={"Data": {(1, 2): xlio.CellEdit(None, "new")}})
    with zipfile.ZipFile(BASE) as a, zipfile.ZipFile(out) as b:
        old, new = a.read("xl/sharedStrings.xml"), b.read("xl/sharedStrings.xml")
    body = old[old.index(b"<si>") : old.index(b"</sst>")]
    assert body in new


def test_a_workbook_without_shared_strings_gains_them(tmp_path):
    from tests.test_patch import save
    from tests.test_read import package
    from tests.test_write import ROWS

    src = save(tmp_path, package(ROWS))
    with zipfile.ZipFile(src) as z:
        assert not any("sharedStrings" in n for n in z.namelist())
    out = tmp_path / "out.xlsx"
    xlio.patch(src, out, cells={"Data": {(9, 1): xlio.CellEdit(None, "made"),
                                         (9, 2): xlio.CellEdit(None, "made")}})  # fmt: skip
    with xlio.open(out) as wb:
        values = {(c.row, c.column): (c.type, c.value) for c in wb["Data"].cells()}
    assert values[9, 1] == values[9, 2] == ("s", "made")
    with zipfile.ZipFile(out) as z:
        assert z.read("xl/sharedStrings.xml").endswith(
            b'count="2" uniqueCount="1"><si><t>made</t></si></sst>'
        )
