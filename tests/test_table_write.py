"""Tables added by the private writer (``xlio._table_write``), as Excel saves them.

Capture ``add_parts`` (both platforms) holds the parts Excel saved for two tables; the writer's
part for the second (E1:F3, columns ``Column1`` and ``Column2``, TableStyleLight9, no totals)
equals Excel's but for the revision ids, which are random.
"""

from __future__ import annotations

import re
import zipfile
from contextlib import ExitStack
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")
from capture import note_anchor

import xlio
from xlio._book import Book
from xlio._edit import PackageEdit
from xlio._table_write import TableStep, prepare, table_xml, taken_names
from xlio._tables import TableColumn, TableStyleInfo
from xlio._write import Layout, apply

CAPTURES = Path(__file__).parent / "captures"


def _column(name: str, **totals: str) -> TableColumn:
    return TableColumn(0, name, totals.get("function"), totals.get("label"), None, None, None,
                       None, None)  # fmt: skip


def _uids(text: str) -> str:
    return re.sub(r'(xr3?:uid)="\{[0-9A-F-]{36}\}"', r'\1="{}"', text)


@pytest.mark.parametrize(
    "path", [CAPTURES / "add_parts.tsv", CAPTURES / "windows" / "add_parts.tsv"]
)
def test_the_part_is_excel_s(path):
    rows = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    excel = next(r[3] for r in rows if r[:3] == ["tables saved", "part", "xl/tables/table2.xml"])
    style = TableStyleInfo("TableStyleLight9", False, False, True, False)
    step = TableStep((1, 5, 3, 6), [_column("Column1"), _column("Column2")], style=style)
    ours = table_xml(2, "Table2", step).decode().replace("\r\n", "\\r\\n")
    assert _uids(ours) == _uids(excel)


def _add(base: Path, out: Path, steps: list[TableStep]) -> list[str]:
    with Book(base, None) as book, ExitStack() as stack:
        edit = PackageEdit(book.package)
        part = book.sheet("Data").part
        with xlio.open(base) as wb:
            names, hooks, inserts = prepare(edit, wb["Data"], part, steps, *taken_names(wb, edit))
        layout = Layout(rows={}, elements=hooks, inserts=inserts)
        apply(book, edit, stack, {}, edits={"Data": {}}, layouts={"Data": layout},
              full_calc_on_load=None)  # fmt: skip
        edit.save(out, base)
    return names


def test_a_table_is_added_and_listed(tmp_path):
    base, out = tmp_path / "plain.xlsx", tmp_path / "out.xlsx"
    note_anchor._plain(base)
    columns = [_column("One", label="Total"), _column("Two", function="sum")]
    names = _add(base, out, [TableStep((1, 1, 4, 2), columns, totals=True)])
    assert names == ["Table1"]
    with xlio.open(out) as wb:
        (table,) = wb["Data"].tables
        assert (table.name, table.ref, table.totals_row_count) == ("Table1", "A1:B4", 1)
        assert [c.name for c in table.columns] == ["One", "Two"]
        assert table.autofilter is not None
    with zipfile.ZipFile(out) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
    assert re.search(
        r'<tableParts count="1"><tablePart r:id="rId\d+"/></tableParts></worksheet>', sheet
    )


@pytest.mark.parametrize(("step", "message"), [
    (TableStep((1, 1, 3, 2), [_column("A")]), "one column per column"),
    (TableStep((1, 1, 3, 2), [_column("A"), _column("a")]), "must differ"),
    (TableStep((1, 1, 1, 1), [_column("A")]), "data row"),
    (TableStep((1, 1, 3, 1), [_column("A")], name="R1C1"), "not a name"),
])  # fmt: skip
def test_what_a_table_refuses(step, message, tmp_path):
    base = tmp_path / "plain.xlsx"
    note_anchor._plain(base)
    with pytest.raises(ValueError, match=message):
        _add(base, tmp_path / "out.xlsx", [step])


def test_tables_do_not_overlap(tmp_path):
    base, out = tmp_path / "plain.xlsx", tmp_path / "out.xlsx"
    note_anchor._plain(base)
    _add(base, out, [TableStep((1, 1, 3, 1), [_column("A")])])
    with pytest.raises(ValueError, match="overlaps"):
        _add(out, tmp_path / "again.xlsx", [TableStep((2, 1, 4, 2), [_column("A"), _column("B")])])
    assert _add(out, tmp_path / "again.xlsx", [TableStep((1, 3, 3, 3), [_column("C")])]) == [
        "Table2"
    ]


@pytest.mark.parametrize(
    ("case", "name", "style"),
    [("table", "Table1", TableStyleInfo("TableStyleMedium9", False, False, True, False)),
     ("table named", "Sales", TableStyleInfo(None, False, False, True, False))],
)  # fmt: skip
def test_a_table_excel_adds(case, name, style):
    """Capture ``add_ops`` (Windows): its autoFilter takes the table's own revision id."""
    path = CAPTURES / "windows" / "add_ops.tsv"
    rows = [line.split("\t") for line in path.read_text(encoding="utf-8").splitlines()]
    excel = next(r[3] for r in rows if r[:3] == [case, "part", "xl/tables/table1.xml"])
    step = TableStep((1, 1, 6, 3), [_column(n) for n in ("One", "Two", "Three")], style=style)
    ours = table_xml(1, name, step).decode().replace("\r\n", "\\r\\n")
    assert _uids(ours) == _uids(excel)
    ids = re.findall(r'xr:uid="(\{[^}]*\})"', ours)
    assert len(ids) == 2
    assert ids[0] == ids[1]


def test_a_column_s_differential_formats_are_written(tmp_path):
    """The columns' ``dataDxfId`` (and the header's and totals' ids) as given, in the schema's
    order, after the name as Excel writes them (capture ``table_calc``)."""
    import dataclasses

    base, out = tmp_path / "plain.xlsx", tmp_path / "out.xlsx"
    note_anchor._plain(base)
    one = dataclasses.replace(_column("One", label="Total"), data_dxf_id=0, header_row_dxf_id=1)
    two = dataclasses.replace(_column("Two", function="sum"), data_dxf_id=2, totals_row_dxf_id=3)
    _add(base, out, [TableStep((1, 1, 4, 2), [one, two], totals=True)])
    with xlio.open(out) as wb:
        (table,) = wb["Data"].tables
        assert [(c.header_row_dxf_id, c.data_dxf_id, c.totals_row_dxf_id)
                for c in table.columns] == [(1, 0, None), (None, 2, 3)]  # fmt: skip
    with zipfile.ZipFile(out) as z:
        part = z.read("xl/tables/table1.xml").decode()
    assert re.search(r'name="One" totalsRowLabel="Total" headerRowDxfId="1" dataDxfId="0"/>', part)


def test_an_insert_row(tmp_path):
    """``insert_row``: ``insertRow="1"`` after ``ref``, where the schema places it, read back."""
    base, out = tmp_path / "plain.xlsx", tmp_path / "out.xlsx"
    note_anchor._plain(base)
    _add(base, out, [TableStep((1, 1, 2, 2), [_column("One"), _column("Two")], insert_row=True)])
    with xlio.open(out) as wb:
        (table,) = wb["Data"].tables
        assert table.insert_row
    with zipfile.ZipFile(out) as z:
        assert re.search(r'ref="A1:B2" insertRow="1" totalsRowShown="0"',
                         z.read("xl/tables/table1.xml").decode())  # fmt: skip


def test_add_table_writes_an_insert_row(tmp_path):
    """``Sheet.add_table(insert_row=True)`` keeps the flag to the save (``insertRow="1"``)."""
    base, out = tmp_path / "plain.xlsx", tmp_path / "out.xlsx"
    note_anchor._plain(base)
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        sheet.set(1, 1, "One")
        sheet.set(1, 2, "Two")
        sheet.add_table(1, 1, 2, 2, columns=[_column("One"), _column("Two")], insert_row=True)
        package.save(out)
    with xlio.open(out) as wb:
        (table,) = wb["Data"].tables
        assert table.insert_row
        assert table.name == "Table1"
