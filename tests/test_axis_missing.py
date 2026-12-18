"""An axis whose ``delete`` the file leaves out, read as Excel shows it and shown again (captures
``axis_missing`` and, of xlcraft's, ``chart_defaults``, copied unchanged by
``capture/sibling_captures.py``; both platforms)."""

from __future__ import annotations

import io
import re

import pytest
from capture import axis_missing as suite

import xlio
import xlio.edit
from tests.test_pivot_chart_unlink import _parts
from tests.test_pivot_refresh import CAPTURES, _rows

pytest.importorskip("openpyxl")
pytest.importorskip("xlsxwriter")
CHART = "xl/charts/chart1.xml"
FOLDERS = ("windows", "")
_AXIS = re.compile(r"<c:(?:cat|val)Ax>.*?</c:(?:cat|val)Ax>")


def _excel(folder: str, case: str) -> tuple[str, list[str]]:
    """Excel's chart, and what Excel for Mac told of each axis."""
    rows = _rows(CAPTURES / folder / f"{suite.SUITE}.tsv", case)
    (xml,) = [r[2] for r in rows if r[0] == "part"]
    return xml, [r[2] for r in rows if r[0] == "shown"]


def _deleted(xml: str) -> list[bool]:
    return ['<c:delete val="1"/>' in axis for axis in _AXIS.findall(xml)]


@pytest.mark.parametrize("folder", FOLDERS)
@pytest.mark.parametrize("case", [c for c, (_, _, _, axes) in suite.CASES.items() if not axes])
def test_an_axis_is_read_as_excel_shows_it(folder, case):
    xml, shown = _excel(folder, case)
    with xlio.open(io.BytesIO(suite.base(case))) as book:
        read = [a.delete for a in book.chart(CHART).axes]
        assert read == [a.delete for c in book["One"].charts for a in c.axes]
    assert read == _deleted(xml)
    if not folder:
        assert shown == [str(not d) for d in read]


_SAID = {"none": "", "excel": "Microsoft Excel", "other": "Other"}


@pytest.mark.parametrize("name", ["chart_defaults_mac.tsv", "windows/chart_defaults.tsv"])
def test_what_the_workbook_says_wrote_it_decides(name):
    """Every pair of a ``lastEdited`` with an application and its version."""
    text = (CAPTURES / "xlcraft" / name).read_text("utf-8")
    seen = 0
    for line in text.splitlines():
        case, *rest = line.split("\t")
        found = re.fullmatch(r"edited_(\w+)-app_([a-z]+)_?(\d*)", case)
        if found is None or rest[0] != "chart1.xml":
            continue
        edited, application, version = found.groups()
        says = {"file": "" if edited == "none" else edited}
        if application == "none":
            says["version"] = ""
        else:
            says["application"] = _SAID[application]
            says["version"] = f"{version}.0000" if version else " "
        with xlio.open(io.BytesIO(suite.written("xlsxwriter", "column", says))) as book:
            chart = book.chart(CHART)
        read = [int(a.delete) for a in chart.axes]
        assert rest[2] == f"catAx={read[0]} valAx={read[1]}", case
        assert f"varyColors={int(chart.groups[0].vary_colors or 0)} " in rest[4], case
        seen += 1
    assert seen == 32


# the ribbon's menu hides axes that show: not this one's
_SHOWN = [c for c, (_, _, _, axes) in suite.CASES.items() if axes and c != "xlsxwriter_app_16_both"]


@pytest.mark.parametrize("folder", FOLDERS)
@pytest.mark.parametrize("case", _SHOWN)
def test_an_axis_is_shown_again_as_excel_shows_it(folder, case):
    _, kind, _, axes = suite.CASES[case]
    data, out = suite.base(case), io.BytesIO()
    with xlio.open(io.BytesIO(data)) as book:
        before = book.chart(CHART).axes
    platform = "windows" if folder else "mac"
    with xlio.edit.open(io.BytesIO(data), platform=platform) as package:
        for axis, name in zip(before, ("category", "value"), strict=True):
            if name in axes:
                package.chart(CHART).set_axis(axis.where, deleted=False)
        package.save_to(out)
    xml, told = _excel(folder, case)
    with xlio.open(out) as book:
        after = [a.delete for a in book.chart(CHART).axes]
    assert after == _deleted(xml)
    assert folder or told == [str(not d) for d in after]
    # Excel changes the mark alone, and on Windows tick marks of none, in what it saves anyway
    stored, ours = (_parts(d)[CHART] for d in (data, out.getvalue()))
    mark = re.compile(rb'<(?:c:)?(?:delete|majorTickMark) val="\w+" ?/>')
    assert mark.sub(b"", ours) == mark.sub(b"", stored)
    ticks = re.compile(r'<(?:c:)?majorTickMark val="(\w+)"')
    if case.startswith("openpyxl"):
        assert ticks.findall(ours.decode()) == ticks.findall(xml)
        saved, _ = _excel(folder, f"openpyxl_{kind}")
        plain = re.compile(
            r'<c:(?:delete|majorTickMark) val="\w+"/>|(?:axId|crossAx) val="\d+"'
            r'|uniqueId val="[^"]*"'
        )
        assert plain.sub("", xml) == plain.sub("", saved)


def test_an_axis_that_shows_keeps_its_tick_marks():
    says = {"application": "Microsoft Excel"}  # and openpyxl's version, 3.1: its axes show
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(suite.written("openpyxl", "column", says))) as package:
        package.chart(CHART).set_axis("chart/plotArea/valAx", deleted=False)
        package.save_to(out)
    axes = re.findall(rb"<valAx>.*?</valAx>", _parts(out.getvalue())[CHART])
    assert b'<delete val="0" />' in axes[0]
    assert b'<majorTickMark val="none" />' in axes[0]
