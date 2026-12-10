"""``set_autofilter`` and ``set_sort_state`` against Excel's own (capture ``filter_sort``).

Each filter and sort state Excel wrote is read back and written by xlio on the same base, the
rows Excel hid hidden by the caller: the elements and the ``_FilterDatabase`` name come out as
Excel's, but for the ``xr:uid`` revision id Excel gives the filter.
"""

from __future__ import annotations

import dataclasses
import io
import re
import xml.etree.ElementTree as ET
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it

from capture import filter_color, filter_off, filter_sort

import xlio.edit
from xlio._tables import read_autofilter, read_sort_state
from xlio.edit import RowChange

CAPTURES = Path(__file__).parent / "captures"
MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"


def _captured(platform: str) -> dict[str, dict[str, str]]:
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    out: dict[str, dict[str, str]] = {}
    for line in (folder / "filter_sort.tsv").read_text(encoding="utf-8").splitlines():
        if line and not line.startswith(("#", "case\t")):
            case, _, index, xml = line.split("\t", 3)
            out.setdefault(case, {})[index] = xml
    return out


def _element(xml: str) -> ET.Element:
    xml = re.sub(r"\s+xr:uid=\"[^\"]*\"|\s+xmlns:\w+=\"[^\"]*\"", "", xml)
    return ET.fromstring(xml.replace("<autoFilter", f'<autoFilter xmlns="{MAIN}"', 1)
                         .replace("<sortState", f'<sortState xmlns="{MAIN}"', 1))  # fmt: skip


def _plain(xml: str) -> str:
    return re.sub(r"\s+xr:uid=\"[^\"]*\"|\s+xmlns:\w+=\"[^\"]*\"", "", xml)


@pytest.mark.parametrize("platform", ["mac", "windows"])
@pytest.mark.parametrize("case", list(filter_sort.CASES))
def test_filters_and_sorts_as_excel_writes_them(tmp_path, platform, case):
    excel = _captured(platform)[case]
    if "autoFilter" not in excel:
        pytest.skip("Excel for Mac's AppleScript did not take this filter")
    base = filter_sort.bases(tmp_path)[case]
    out = io.BytesIO()
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        if excel["autoFilter"] != "absent":
            sheet.set_autofilter(read_autofilter(_element(excel["autoFilter"])))
        if excel["sortState"] != "absent":
            sheet.set_sort_state(read_sort_state(_element(excel["sortState"])))
        for row in excel["hidden"].split():
            if row != "none":
                sheet.set_rows(int(row), int(row), RowChange(hidden=True))
        package.save_to(out)
    ours = {r[1]: r[2] for r in filter_sort.records(out.getvalue())}
    for key in ("autoFilter", "sortState", "_FilterDatabase", "hidden"):
        assert _plain(ours[key]) == _plain(excel[key]), key
    assert ours["sortState"] == excel["sortState"]  # xlrd2 declared on it, as Excel does


def _off(platform: str) -> dict[str, dict[str, str]]:
    folder = CAPTURES / "windows" if platform == "windows" else CAPTURES
    out: dict[str, dict[str, str]] = {}
    for line in (folder / "filter_off.tsv").read_text(encoding="utf-8").splitlines():
        if line and not line.startswith(("#", "case\t")):
            case, _, index, xml = line.split("\t", 3)
            out.setdefault(case, {})[index] = xml
    return out


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_removing_a_filter_keeps_its_name(tmp_path, platform):
    """Excel keeps ``_xlnm._FilterDatabase`` when a filter is removed (capture ``filter_off``)."""
    excel = _off(platform)["removed by keys"]
    base = filter_off.bases(tmp_path)["removed by keys"]
    on, off = io.BytesIO(), io.BytesIO()
    with xlio.edit.open(base) as package:
        package.sheet("Data").set_autofilter(xlio.AutoFilter("A1:C7"))
        package.save_to(on)
    with xlio.edit.open(io.BytesIO(on.getvalue())) as package:
        package.sheet("Data").set_autofilter(None)
        package.save_to(off)
    records = {r[1]: r[2] for r in filter_sort.records(off.getvalue())}
    for key in ("autoFilter", "_FilterDatabase"):
        assert records[key] == excel[key], key


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_a_filter_of_blanks_alone(tmp_path, platform):
    """``<filters blank="1"/>``, self-closed, as Excel writes it (capture ``filter_off``)."""
    excel = _off(platform)["blanks"]
    base = filter_off.bases(tmp_path)["blanks"]
    out = io.BytesIO()
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        sheet.set_autofilter(read_autofilter(_element(excel["autoFilter"])))
        for row in excel["hidden"].split():
            sheet.set_rows(int(row), int(row), RowChange(hidden=True))
        package.save_to(out)
    ours = {r[1]: r[2] for r in filter_sort.records(out.getvalue())}
    for key in ("autoFilter", "_FilterDatabase", "hidden"):
        assert _plain(ours[key]) == _plain(excel[key]), key


def test_a_color_filter_without_a_fill_entry():
    """``<colorFilter/>`` and ``<colorFilter cellColor="0"/>``, as Excel writes them for an empty
    fill or font color (no ``dxfId``)."""
    from xlio._filter_write import autofilter_element
    from xlio._tables import ColorFilter, FilterColumn

    columns = (FilterColumn(0, color=ColorFilter(None)),
               FilterColumn(1, color=ColorFilter(None, cell_color=False)))  # fmt: skip
    element = autofilter_element("", xlio.AutoFilter("A1:B5", columns))
    assert element == (
        '<autoFilter ref="A1:B5"><filterColumn colId="0"><colorFilter/></filterColumn>'
        '<filterColumn colId="1"><colorFilter cellColor="0"/></filterColumn></autoFilter>'
    )
    assert read_autofilter(_element(element)).columns == columns


def _color(case: str) -> dict[str, str]:
    out: dict[str, str] = {}
    text = (CAPTURES / "windows" / "filter_color.tsv").read_text(encoding="utf-8")
    for line in text.splitlines():
        if line.startswith(case + "\t"):
            _, _, index, xml = line.split("\t", 3)
            out[index] = xml
    return out


@pytest.mark.parametrize("case", ["fill", "two fills", "font", "fill and font"])
def test_colour_filters_with_their_own_formats(tmp_path, case):
    """Each colour filter its own dxf, as Excel writes them (capture ``filter_color``, Windows)."""
    from xlio._styles import read_differential_formats

    excel = _color(case)
    dxfs = read_differential_formats(ET.fromstring(
        excel["dxfs"].replace("<dxfs", f'<dxfs xmlns="{MAIN}"', 1)))  # fmt: skip
    autofilter = read_autofilter(_element(excel["autoFilter"]))
    base = filter_color.bases(tmp_path)[case]
    out = io.BytesIO()
    with xlio.edit.open(base) as package:
        ids = {}
        # Excel's save lists the dxf made last first: add them in that order to compare
        for column in reversed(autofilter.columns):
            assert column.color is not None
            assert column.color.dxf_id is not None
            ids[column.column_id] = package.styles.add_differential(dxfs[column.color.dxf_id])
        columns = tuple(
            dataclasses.replace(c, color=dataclasses.replace(c.color, dxf_id=ids[c.column_id]))
            for c in autofilter.columns if c.color is not None
        )  # fmt: skip
        sheet = package.sheet("Data")
        sheet.set_autofilter(dataclasses.replace(autofilter, columns=columns))
        for row in excel["hidden"].split():
            sheet.set_rows(int(row), int(row), RowChange(hidden=True))
        package.save_to(out)
    ours = {r[1]: r[2] for r in filter_color.records(out.getvalue())}
    for key in ("autoFilter", "_FilterDatabase", "hidden", "dxfs"):
        assert _plain(ours[key]) == _plain(excel[key]), key
