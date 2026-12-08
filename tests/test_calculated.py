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
        ("table_dxf", "built-in", table_dxf.CASES["built-in"][0], CalculatedColumn("C3*D3", "0%")),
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


def _dxf_numbers(suite: str, platform: str) -> dict[int, tuple[int, str]]:
    """Built-in id -> the dxf's id and code, from a capture's typed cases."""
    import html

    found = {}
    path = CAPTURES / platform / f"{suite}.tsv"
    for line in path.read_text("utf-8").splitlines():
        case, kind, index, xml = [*line.split("\t"), "", "", ""][:4]
        if kind == "styles" and index == "dxfs" and re.fullmatch(r"column \d+", case):
            m = re.search(r'<numFmt numFmtId="(\d+)" formatCode="([^"]*)"/>', xml)
            if m:
                found[int(case.split()[1])] = (int(m[1]), html.unescape(m[2]))
    return found


@pytest.mark.parametrize("platform", ["", "windows"])
def test_a_built_in_format_takes_excels_own_id_and_code_in_a_dxf(platform):
    """Captures ``dxf_ids`` and ``dxf_ids_rest``: by the code a cell's format gives it."""
    from xlio._restyle import BUILTIN_FORMATS, RECORDED_FORMATS, StylesEdit

    excel = _dxf_numbers("dxf_ids", platform) | _dxf_numbers("dxf_ids_rest", platform)
    assert len(excel) == 34
    by_id = {n: c for c, n in BUILTIN_FORMATS.items()} | RECORDED_FORMATS
    locale = {"": {14: "m/d/yy", 22: "m/d/yy h:mm"}, "windows": {14: "m/d/yyyy",
              22: "m/d/yyyy h:mm"}}[platform] | {15: "d-mmm-yy", 16: "d-mmm", 17: "mmm-yy",
              18: "h:mm AM/PM", 19: "h:mm:ss AM/PM", 20: "h:mm", 21: "h:mm:ss"}  # fmt: skip
    styles = StylesEdit(b'<styleSheet><dxfs count="0"/></styleSheet>')
    for number, (dxf_id, dxf_code) in excel.items():
        code = locale.get(number) or by_id.get(number) or dxf_code
        assert styles.dxf_number_format(code) == (dxf_id, dxf_code), number


def test_a_custom_format_in_a_dxf_is_not_added_to_the_number_formats():
    """Capture ``dxf_ids``, case ``cf 0.000`` (Windows): id 164, ``numFmts`` absent."""
    from xlio._restyle import StylesEdit

    rows = [line.split("\t") for line in
            (CAPTURES / "windows" / "dxf_ids.tsv").read_text("utf-8").splitlines()]  # fmt: skip
    excel = {(r[1], r[2]): r[3] for r in rows if r[0] == "cf 0.000"}
    assert excel["styles", "numFmts"] == "absent"
    assert '<numFmt numFmtId="164" formatCode="0.000"/>' in excel["styles", "dxfs"]
    styles = StylesEdit(b'<styleSheet><dxfs count="0"/></styleSheet>')
    assert styles.dxf_number_format("0.000") == (164, "0.000")
    assert styles.records["numFmts"] == []


def _edited(tmp_path: Path, options: tuple[str, ...], calls: list[tuple[str, str, object]]) -> Path:
    import xlio.edit

    base, out = tmp_path / "base.xlsx", tmp_path / "edited.xlsx"
    table_calc._book(base, options)
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        for table, column, calculated in calls:
            sheet.set_calculated_column(table, column, calculated)  # type: ignore[arg-type]
        package.save(out)
    return out


@pytest.mark.parametrize(
    ("suite", "case", "options", "calculated"),
    [
        ("table_calc", "a1", (), CalculatedColumn("C3*D3")),
        ("table_calc", "total row", ("totals",), CalculatedColumn("C3*D3")),
        ("table_dxf", "built-in", table_dxf.CASES["built-in"][0], CalculatedColumn("C3*D3", "0%")),
    ],
)  # fmt: skip
def test_xlio_edit_writes_a_calculated_column_as_patch_does(
    tmp_path, suite, case, options, calculated
):
    """``xlio.edit.Sheet.set_calculated_column``: Excel's column and dxfs, as ``patch``."""
    out = _edited(tmp_path, options, [("table1", "TOTAL", calculated)])
    table, styles = _parts(out)
    excel = _excel(suite, case)
    assert _column(table) == _column(excel["part", "xl/tables/table1.xml"])
    assert _dxfs(styles) == _dxfs(excel["styles", "dxfs"])


def test_xlio_edit_none_and_a_later_call(tmp_path):
    """A later call replaces an earlier one; ``None`` keeps ``dataDxfId`` (case ``cleared``)."""
    made = _edited(tmp_path, (), [("Table1", "Total", CalculatedColumn("C3+D3"))])
    import xlio.edit

    out = tmp_path / "out.xlsx"
    with xlio.edit.open(made) as package:
        sheet = package.sheet("Data")
        sheet.set_calculated_column("Table1", "Total", CalculatedColumn("C3*D3"))
        sheet.set_calculated_column("Table1", "Total", None)
        package.save(out)
    table, _ = _parts(out)
    assert _column(table) == _column(
        _excel("table_calc", "cleared")["part", "xl/tables/table1.xml"]
    )


def test_xlio_edit_a_table_added_in_the_same_edit(tmp_path):
    import xlio.edit

    base, out = tmp_path / "base.xlsx", tmp_path / "out.xlsx"
    table_calc._book(base, ())
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        columns = [xlio.TableColumn(0, n) for n in ("A", "B")]
        name = sheet.add_table(10, 2, 12, 3, columns=columns, name="Second")
        sheet.set_calculated_column(name, "b", CalculatedColumn("B11*2", "0.00"))
        package.save(out)
    with xlio.open(out) as book:
        second = next(t for t in book["Data"].tables if t.display_name == "Second")
        assert second.columns[1].calculated_formula == "B11*2"
        dxf = book.styles.differential_formats[second.columns[1].data_dxf_id or 0]
        assert (dxf.number_format_id, dxf.number_format) == (2, "0.00")


@pytest.mark.parametrize(
    ("table", "column", "calculated", "error", "message"),
    [
        ("Nope", "Total", CalculatedColumn("C3*D3"), KeyError, "no table named 'Nope'"),
        ("Table1", "Nope", CalculatedColumn("C3*D3"), KeyError, "has no column 'Nope'"),
        ("Table1", "Total", CalculatedColumn("=C3*D3"), ValueError, "without '='"),
    ],
)
def test_xlio_edit_refuses_at_the_call(tmp_path, table, column, calculated, error, message):
    import xlio.edit

    base = tmp_path / "base.xlsx"
    table_calc._book(base, ())
    with xlio.edit.open(base) as package:
        with pytest.raises(error, match=message):
            package.sheet("Data").set_calculated_column(table, column, calculated)
        assert not package.sheet("Data").changed


def test_xlio_edit_adds_a_columns_dxf_once_across_saves(tmp_path):
    """Each save of a pending calculated column writes the same single dxf."""
    import io

    import xlio.edit

    base = tmp_path / "base.xlsx"
    table_calc._book(base, ())
    with xlio.edit.open(base) as package:
        package.sheet("Data").set_calculated_column(
            "Table1", "Total", CalculatedColumn("C3*D3", "0.00")
        )
        saved = []
        for _ in range(3):
            buffer = io.BytesIO()
            package.save_to(buffer)
            saved.append(buffer.getvalue())
        package.workbook().close()
        package.save(tmp_path / "out.xlsx")
        saved.append((tmp_path / "out.xlsx").read_bytes())
    for data in saved:
        with zipfile.ZipFile(io.BytesIO(data)) as z:
            table = z.read("xl/tables/table1.xml").decode()
            styles = z.read("xl/styles.xml").decode()
        assert styles.count("<dxf>") == 1
        assert re.search(r'<tableColumn [^>]*name="Total"[^>]*dataDxfId="0"', table)
