"""``patch``'s ``calculated_formulas``: a table column made a calculated column, as in Excel.

Against captures ``table_calc`` and ``table_dxf`` (Excel for Mac; the Windows twins under
``tests/captures/windows/`` are alike but for creation ids).
"""

from __future__ import annotations

import re
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")
from capture import table_calc, table_dxf

import xlio
from xlio import CalculatedColumn

CAPTURES = Path(__file__).parent / "captures"
UID = re.compile(r' xr3:uid="\{[0-9A-F-]{36}\}"')


def _excel(suite: str, case: str) -> dict[tuple[str, str], str]:
    rows = [line.split("\t") for line in (CAPTURES / f"{suite}.tsv").read_text("utf-8").splitlines()
            if not line.startswith("#")]  # fmt: skip
    return {(r[1], r[2]): r[3] for r in rows if r[0] == case}


def _column(table: str, name: str = "Total") -> str:
    m = re.search(rf'<tableColumn [^>]*name="{name}"[^>]*?(?:/>|>.*?</tableColumn>)', table)
    assert m is not None, table
    return UID.sub("", m[0])


def _dxfs(styles: str) -> list[str]:
    m = re.search(r"<dxfs\b[^>]*/>|<dxfs\b.*?</dxfs>", styles, re.S)
    assert m is not None
    return re.findall(r"<dxf>.*?</dxf>", m[0])


def _parts(path: Path) -> tuple[str, str]:
    with zipfile.ZipFile(path) as z:
        return z.read("xl/tables/table1.xml").decode(), z.read("xl/styles.xml").decode()


def _patched(tmp_path: Path, options: tuple[str, ...], wanted: object) -> tuple[str, str]:
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    table_calc._book(base, options)
    xlio.patch(base, out, calculated_formulas=wanted)  # type: ignore[arg-type]
    return _parts(out)


@pytest.mark.parametrize(
    ("suite", "case", "options", "calculated"),
    [
        ("table_calc", "a1", (), CalculatedColumn("C3*D3")),
        ("table_calc", "later row", (), CalculatedColumn("C3*D3")),
        ("table_calc", "replaced", (), CalculatedColumn("C3+D3")),
        ("table_calc", "structured", (),
         CalculatedColumn("Table1[[#This Row],[Qty]]*Table1[[#This Row],[Price]]")),
        ("table_calc", "total row", ("totals",), CalculatedColumn("C3*D3")),
        ("table_dxf", "typed later", table_dxf.CASES["typed later"][0],
         CalculatedColumn("C3*D3", "0.00")),
        ("table_dxf", "typed first", table_dxf.CASES["typed first"][0],
         CalculatedColumn("C3*D3", "0.00")),
        ("table_dxf", "typed bold", table_dxf.CASES["typed bold"][0],
         CalculatedColumn("C3*D3", "0.00")),
        ("table_dxf", "every row", table_dxf.CASES["every row"][0],
         CalculatedColumn("C3*D3", "0.00")),
    ],
)  # fmt: skip
def test_a_calculated_column_is_written_as_excel_records_it(
    tmp_path, suite, case, options, calculated
):
    excel = _excel(suite, case)
    table, styles = _patched(tmp_path, options, {"Table1": {"Total": calculated}})
    assert _column(table) == _column(excel["part", "xl/tables/table1.xml"])
    assert _dxfs(styles) == _dxfs(excel["styles", "dxfs"])
    for name in ("Item", "Qty", "Price"):
        assert _column(table, name) == _column(excel["part", "xl/tables/table1.xml"], name)


def test_the_column_data_format_replaces_the_one_it_had(tmp_path):
    """Excel points ``dataDxfId`` at the typed cell's format (capture ``table_calc``, case
    ``formatted``); xlio appends that format, keeping the column's old one in the list, which
    Excel's next save drops."""
    excel = _excel("table_calc", "formatted")
    table, styles = _patched(
        tmp_path, ("format",), {"table1": {"total": CalculatedColumn("C3*D3")}}
    )
    column = _column(table)
    assert column == _column(excel["part", "xl/tables/table1.xml"]).replace(
        'dataDxfId="0"', 'dataDxfId="1"'
    )
    assert _dxfs(styles)[1] == _dxfs(excel["styles", "dxfs"])[0]
    with xlio.open(tmp_path / "out.xlsx") as book:
        (read,) = book["Data"].tables
        assert read.columns[3].calculated_formula == "C3*D3"
        assert read.columns[3].data_dxf_id == 1


def test_none_removes_the_formula_and_keeps_the_data_format(tmp_path):
    """As clearing every data cell does (capture ``table_calc``, case ``cleared``)."""
    base, made, out = tmp_path / "base.xlsx", tmp_path / "made.xlsx", tmp_path / "out.xlsx"
    table_calc._book(base, ())
    xlio.patch(base, made, calculated_formulas={"Table1": {"Total": CalculatedColumn("C3*D3")}})
    xlio.patch(made, out, calculated_formulas={"Table1": {"Total": None}})
    table, _ = _parts(out)
    excel = _excel("table_calc", "cleared")
    assert _column(table) == _column(excel["part", "xl/tables/table1.xml"])


def test_every_other_byte_of_the_table_part_is_kept(tmp_path):
    base = tmp_path / "base.xlsx"
    table_calc._book(base, ("totals",))
    before, _ = _parts(base)
    after, _ = _patched(tmp_path, ("totals",), {"Table1": {"Total": CalculatedColumn("C3*D3")}})
    old, new = _column(before), _column(after)
    assert after.replace(new, old) == before


@pytest.mark.parametrize(
    ("wanted", "message"),
    [
        ({"Nope": {"Total": CalculatedColumn("C3*D3")}}, "no table named 'Nope'"),
        ({"Table1": {"Nope": CalculatedColumn("C3*D3")}}, "has no column 'Nope'"),
        ({"Table1": {"Total": CalculatedColumn("=C3*D3")}}, "without '='"),
    ],
)
def test_a_name_or_formula_refused_writes_nothing(tmp_path, wanted, message):
    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    table_calc._book(base, ())
    with pytest.raises(ValueError, match=message):
        xlio.patch(base, out, calculated_formulas=wanted)
    assert not out.exists()


@pytest.mark.parametrize("platform", ["", "windows/"])
def test_excel_fills_a_row_added_to_a_column_xlio_made_calculated(platform):
    """Capture ``table_grow``: Excel opens xlio's file and fills the row a person adds."""
    rows = [line.split("\t") for line in
            (CAPTURES / f"{platform}table_grow.tsv").read_text("utf-8").splitlines()
            if not line.startswith("#")]  # fmt: skip
    cells = {(r[0], r[2]): r[3] for r in rows if r[1] == "cell"}
    assert cells["plain", "E8"] == "absent"
    assert cells["xlio a1", "E8"].startswith('<c r="E8" s="1"><f>C8*D8</f>')
    structured = "Table1[[#This Row],[Qty]]*Table1[[#This Row],[Price]]"
    assert cells["xlio structured", "E8"].startswith(f'<c r="E8" s="1"><f>{structured}</f>')
