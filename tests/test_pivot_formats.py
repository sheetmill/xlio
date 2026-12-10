"""``refresh_pivot`` on pivot tables with formats of their own (``<formats>``), against Excel's.

``tests/files/pivot_formats``: a pivot table Excel for Windows built (``base.xlsx``: Region and
Product on the rows, Year on the columns, Sum of Amount, at ``Pivot!A3``), workbooks in which Excel
formatted part of a pivot table (through its object model or by keys), and templates: format
records written into ``base.xlsx`` (:func:`_template`), some of them on the table laid out with
Region's subtotals at the bottom or in tabular form. Each was refreshed by Excel for Windows and by
Excel for Mac after its source changed (North gone, South added); ``refreshed.tsv`` records the
cells whose value or format then differ from the same layout's unformatted refresh
(``<layout>.refreshed.xlsx``), the same on both platforms. xlio refreshes each input from what
Excel's refresh gives and must write every cell of sheet ``Pivot`` as Excel did, and keep the
records as they are.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path
from typing import Any

import pytest
from capture import pivot_formats, pivot_formats_pages, pivot_formats_styles, pivot_pages
from capture.pivot_formats import (
    _ALL,
    _DAT,
    _LAB,
    FORMATTED,
    TEMPLATES,
    cells,
    template,
)

import xlio
import xlio.edit

FILES = Path(__file__).parent / "files" / "pivot_formats"


def _excel() -> dict[str, dict[str, tuple[str, ...] | None]]:
    rows: dict[str, dict[str, tuple[str, ...] | None]] = {}
    for line in (FILES / "refreshed.tsv").read_text(encoding="utf-8").splitlines():
        if line.startswith(("#", "case\t")):
            continue
        case, platform, cell, value, *form = line.split("\t")
        assert platform == "both"
        rows.setdefault(case, {})[cell] = None if form == ["absent"] else (value, *form)
    return rows


EXCEL = _excel()
CASES = {c: (layout, None) for layout, cs in FORMATTED.items() for c in cs} | {
    c: (layout, (formats, extra)) for c, (layout, formats, extra) in TEMPLATES.items()
}


def _input(case: str) -> bytes:
    layout, made = CASES[case]
    if made is None:
        return (FILES / f"{case}.xlsx").read_bytes()
    return template(layout, *made)


def _refreshed(layout: str) -> Any:
    """What Excel's refresh of a table of ``layout`` gives, as ``refresh_pivot`` takes it."""
    from tests.test_pivot_refresh import _refresh_of

    book = xlio.open(FILES / f"{layout}.refreshed.xlsx")
    (table,) = book["Pivot"].pivot_tables
    cells = {(c.row, c.column): c.value for c in book["Pivot"].cells()}
    return _refresh_of(table, list(table.cache.records()), cells)


def _ours(data: bytes, layout: str, platform: str) -> bytes:
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data), platform=platform) as package:
        package.sheet("Pivot").refresh_pivot("PT", _refreshed(layout))
        package.save_to(out)
    return out.getvalue()


def _formats(data: bytes) -> bytes:
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        part = z.read("xl/pivotTables/pivotTable1.xml")
    found = re.search(rb"<formats\b.*?</formats>", part, re.S)
    return found[0] if found else b""


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", sorted(CASES))
def test_a_refresh_formats_the_cells_as_excel_does(case, platform):
    layout = CASES[case][0]
    data = _input(case)
    ours = _ours(data, layout, platform)
    expected: dict[str, tuple[str, ...] | None] = {
        **cells((FILES / f"{layout}.refreshed.xlsx").read_bytes()),
        **EXCEL.get(case, {}),
    }
    assert cells(ours) == {k: v for k, v in expected.items() if v is not None}
    assert _formats(ours) == _formats(data)  # the records kept as they are


def test_every_case_excel_formatted_differently_is_here():
    assert set(EXCEL) <= set(CASES)


@pytest.mark.parametrize(
    ("made", "message"),
    [
        (("outline", [("red", (_LAB, [(0, [2], "")]))], {}), "in outline form"),
        (("compact", [("red", (_LAB, [(0, [3], "")]))], {}), "not a data item"),
        (("compact", [("red", ('type="data" fieldPosition="0"', []))], {}), "of type data"),
        (("compact", [("red", ('outline="0" ' + _DAT, [(0, [2], _ALL), (1, [1], _ALL)]))], {}),
         "two references flagged"),
        (("compact", [("red", ('field="0" type="button" dataOnly="0" labelOnly="1" '
                               'axis="axisPage" fieldPosition="0"', []))], {}), "on a page field"),
        (("compact", [("red", ('dataOnly="0" labelOnly="1" fieldPosition="0"',
                               [(0, [2], ""), (4294967294, [0], 'selected="0"')]))], {}),
         "more than one axis"),
    ],
)  # fmt: skip
def test_shapes_not_captured_are_refused_by_name(made, message):
    data = template(*made)
    with pytest.raises(ValueError, match=message):
        _ours(data, "compact", "windows")


def test_a_differential_protection_is_refused():
    data = template("compact", [("red", ('outline="0" ' + _DAT, []))], {})
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename == "xl/styles.xml":
                locked = b'<dxf><protection locked="0"/></dxf>'
                body = re.sub(rb"<dxf>.*?</dxf>", locked, body, count=1)
            dst.writestr(info, body)
    with pytest.raises(ValueError, match="setting protection"):
        _ours(out.getvalue(), "compact", "windows")


def _captured(platform: str) -> dict[str, dict[str, tuple[str, ...]]]:
    folder = Path(__file__).parent / "captures" / ("windows" if platform == "windows" else "")
    out: dict[str, dict[str, tuple[str, ...]]] = {}
    for line in (folder / "pivot_formats.tsv").read_text(encoding="utf-8").splitlines():
        if line.startswith(("#", "case\t")):
            continue
        case, kind, cell, *rest = line.split("\t")
        assert kind == "cell"
        out.setdefault(case, {})[cell] = tuple(rest)
    return out


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_formats.CASES))
def test_differential_fills_as_excel_lays_them(case, platform):
    """No pattern as no fill; a solid fill's colors swapped (capture ``pivot_formats``)."""
    ours = _ours(pivot_formats._base(case), "compact", platform)
    assert cells(ours) == _captured(platform)[case]


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_formats_pages.CASES))
def test_formats_beside_page_fields(case, platform):
    """Beside page fields; type all takes the page fields' cells (``pivot_formats_pages``)."""
    from tests.test_pivot_refresh import _refresh

    built = pivot_formats_pages.CASES[case][0]
    refresh = _refresh(pivot_pages.FILES / f"{built}.after.xlsx")
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(pivot_formats_pages._base(case)), platform=platform) as p:
        p.sheet("Pivot").refresh_pivot("PT", refresh)
        p.save_to(out)
    folder = Path(__file__).parent / "captures" / ("windows" if platform == "windows" else "")
    rows = {}
    for line in (folder / "pivot_formats_pages.tsv").read_text(encoding="utf-8").splitlines():
        if not line.startswith(("#", "case\t")) and line.split("\t", 1)[0] == case:
            _, _, cell, *rest = line.split("\t")
            rows[cell] = tuple(rest)
    assert cells(out.getvalue()) == rows


@pytest.mark.parametrize("platform", ["windows", "mac"])
@pytest.mark.parametrize("case", list(pivot_formats_styles.CASES))
def test_borders_and_alignment_as_excel_lays_them(case, platform):
    """Borders on the outline of a record's cells, a horizontal alignment in place of the
    pivot's (capture ``pivot_formats_styles``)."""
    layout = pivot_formats_styles.CASES[case][0]
    ours = _ours(pivot_formats_styles._base(case), layout, platform)
    folder = Path(__file__).parent / "captures" / ("windows" if platform == "windows" else "")
    rows = {}
    for line in (folder / "pivot_formats_styles.tsv").read_text(encoding="utf-8").splitlines():
        if not line.startswith(("#", "case\t")) and line.split("\t", 1)[0] == case:
            _, _, cell, *rest = line.split("\t")
            rows[cell] = tuple(rest)
    assert cells(ours, borders=True) == rows


@pytest.mark.parametrize("together", [False, True])
def test_a_refusal_while_laying_cells_leaves_nothing_written(together):
    """A refusal that comes while the cells are laid (a differential protection, not captured)
    leaves the package as it was: no cell, merge or format of the table written."""
    data = template("compact", [("red", (_LAB, [(0, [2], "")]))], {})
    with zipfile.ZipFile(io.BytesIO(data)) as src:
        parts = {i.filename: src.read(i) for i in src.infolist()}
    fill = re.search(rb"<dxf>.*?</dxf>", parts["xl/styles.xml"], re.S)
    assert fill is not None
    parts["xl/styles.xml"] = parts["xl/styles.xml"].replace(
        fill[0], b'<dxf><protection locked="0"/></dxf>', 1)  # fmt: skip
    changed = io.BytesIO()
    with zipfile.ZipFile(changed, "w") as dst:
        for name, body in parts.items():
            dst.writestr(name, body)

    def saved(refresh: bool) -> dict[str, bytes]:
        out = io.BytesIO()
        with xlio.edit.open(io.BytesIO(changed.getvalue())) as package:
            if refresh:
                run = (
                    (lambda: package.book.refresh_pivots({("Pivot", "PT"): _refreshed("compact")}))
                    if together
                    else (lambda: package.sheet("Pivot").refresh_pivot("PT", _refreshed("compact")))
                )
                with pytest.raises(ValueError, match="format setting protection"):
                    run()
            package.save_to(out)
        with zipfile.ZipFile(out) as z:
            return {i.filename: z.read(i) for i in z.infolist()}

    assert saved(True) == saved(False)


COLUMNS = Path(__file__).parent / "files" / "pivot_formats_columns"


@pytest.mark.parametrize("path", sorted(COLUMNS.glob("*.xlsx")), ids=lambda p: p.stem)
def test_formats_beside_the_values_field_among_the_columns(path):
    """Excel's refreshes of tables with the values field among two or more column levels, their
    pivot formats of every shape (the values field a column level, an outer column
    item's values its block, subtotal flags its subtotal lines, ``collapsedLevelsAreSubtotals``,
    labels by the deepest level, offsets per piece, page conditions, ``fieldPosition``)."""
    _as_excel_again(path)


ROWS = Path(__file__).parent / "files" / "pivot_formats_rows"


@pytest.mark.parametrize("path", sorted(ROWS.glob("*.xlsx")), ids=lambda p: p.stem)
def test_formats_with_the_values_field_on_the_rows(path):
    """Excel's refreshes of tables with the values field first, between or last on the rows, in
    compact, outline and tabular form, beside column and page fields (the values field a
    row level, an item's values its block of lines, a grand line per data field, ``outline`` the
    blocks' first lines, offsets to the last column and row)."""
    _as_excel_again(path)


def _as_excel_again(path: Path) -> None:
    """The table refreshed from its own data gives Excel's cells and records again."""
    from tests.test_pivot_refresh import _refresh_of

    data = path.read_bytes()
    book = xlio.open(io.BytesIO(data))
    (table,) = book["Pivot"].pivot_tables
    cells = {(c.row, c.column): c.value for c in book["Pivot"].cells()}
    refresh = _refresh_of(table, list(table.cache.records()), cells)
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        package.sheet("Pivot").refresh_pivot("PT", refresh)
        package.save_to(out)
    assert pivot_formats.records(out.getvalue()) == pivot_formats.records(data)

    def records(raw: bytes) -> str:
        with zipfile.ZipFile(io.BytesIO(raw)) as z:
            part = next(n for n in z.namelist() if n.startswith("xl/pivotTables/pivotTable"))
            found = re.search(r"<formats\b.*?</formats>", z.read(part).decode(), re.S)
        return re.sub(r'(<reference [^>]*?) count="\d+"', r"\1", found[0] if found else "")

    assert records(out.getvalue()) == records(data)


CALCULATED = Path(__file__).parent / "files" / "pivot_calc"


@pytest.mark.parametrize("path", sorted(CALCULATED.glob("*.xlsx")), ids=lambda p: p.stem)
def test_tables_with_calculated_fields(path):
    """Excel's refreshes of tables with calculated fields (a cache field with a formula and no
    records' values): refreshed from its own data and cells, the table gives Excel's cells
    again, its calculated fields kept as they were."""
    from tests.test_pivot_refresh import _refresh_of

    data = path.read_bytes()
    book = xlio.open(io.BytesIO(data))
    sheet = next(s for s in book if s.pivot_tables)
    cells = {(c.row, c.column): c.value for c in sheet.cells()}
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        for table in sheet.pivot_tables:
            refresh = _refresh_of(table, list(table.cache.records()), cells)
            package.sheet(sheet.name).refresh_pivot(table.name, refresh)
        package.save_to(out)
    assert pivot_formats.records(out.getvalue()) == pivot_formats.records(data)
    fields = [f for f in xlio.open(io.BytesIO(out.getvalue()))[sheet.name].pivot_tables[0]
              .cache.fields if f.formula is not None]  # fmt: skip
    assert fields == [f for f in sheet.pivot_tables[0].cache.fields if f.formula is not None]
