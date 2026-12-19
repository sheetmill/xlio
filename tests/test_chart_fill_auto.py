"""A bar or area series' automatic fill in a chart with a style part (capture ``chart_fill_auto``,
both platforms)."""

from __future__ import annotations

import io
import re

import pytest
from capture import chart_fill_auto as suite

import xlio
import xlio.edit
from tests.test_chart_add import BOOK, BOX
from tests.test_pivot_refresh import CAPTURES, _rows

_RANDOM = re.compile(r'uniqueId val="[^"]*"|(?:axId|crossAx) val="\d+"')


def _excel(folder: str, case: str) -> str:
    (row,) = _rows(CAPTURES / folder / f"{suite.SUITE}.tsv", case)
    assert row[0] == "part", row
    return row[2]


def _set(xml: str, chart: str, color: str) -> str:
    """Excel's chart, put in a workbook, its series given a color."""
    number = suite.CHARTS[chart][1]
    kind = "areaChart" if chart == "area" else "barChart"
    ser = f"chart/plotArea/{kind}/ser" + (f"[{number - 1}]" if number > 1 else "")
    out = io.BytesIO()
    with xlio.edit.open(BOOK) as package:
        sheet = package.sheet(package.sheet_names[0])
        added = sheet.add_chart(xml.replace("\\r\\n", "\r\n").encode(), box=BOX)
        package.chart(added.part).set_series(ser, color=color)
        package.save_to(out)
    with xlio.open(out) as book:
        return book.parts.read(added.part).decode().replace("\r\n", "\\r\\n")


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize("chart", list(suite.CHARTS))
def test_automatic_is_the_style_s_color_written_out_as_excel_does(folder, chart):
    excel = _excel(folder, f"{chart}_auto")
    assert _RANDOM.sub("", excel) == _RANDOM.sub("", _excel(folder, f"{chart}_saved"))
    assert _set(_excel(folder, f"{chart}_fill"), chart, "auto") == _excel(folder, f"{chart}_fill"
        ).replace(_fill(folder, f"{chart}_fill"), _fill(folder, f"{chart}_saved"))  # fmt: skip
    assert _fill(folder, f"{chart}_auto") == _fill(folder, f"{chart}_saved")


def _fill(folder: str, case: str) -> str:
    """The fill of the series the case changes, whole."""
    series = re.findall(r"<c:ser>.*?</c:ser>", _excel(folder, case))
    look = series[suite.CHARTS[suite.CASES[case][0]][1] - 1].split("<c:spPr>", 1)[1]
    found = re.match(r"<a:solidFill>.*?</a:solidFill>", look)
    assert found is not None
    return found[0]


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize("chart", ["column", "second"])
def test_an_outline_stays(folder, chart):
    excel = _excel(folder, f"{chart}_outlined_auto")
    colored = _set(excel, chart, "FF0000")
    assert colored != excel
    assert _set(colored, chart, "auto") == excel
