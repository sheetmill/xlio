"""xlio's chart setters against Excel making the same change (captures ``chart_features`` and
``chart_template_series``, both platforms)."""

from __future__ import annotations

import io
import re
import zipfile

import pytest
from capture.clear_ops import _one_line

import xlio
import xlio.edit
from tests.test_chart_add import BOOK, BOX
from tests.test_pivot_refresh import CAPTURES, _rows

# what differs from one save to the next: the axes' and series' ids Excel draws at random
_RANDOM = re.compile(r'((?:axId|crossAx) val=")\d+"|((?:uniqueId val|id)=")\{[^"]*\}"')


def _excel(suite: str, folder: str, case: str) -> str:
    (xml,) = [r[2] for r in _rows(CAPTURES / folder / f"{suite}.tsv", case)
              if r[0] == "part" and r[1] == "xl/charts/chart1.xml"]  # fmt: skip
    return xml


def _changed(chart: bytes, change) -> str:  # type: ignore[no-untyped-def]
    """Chart part ``chart`` added to a sheet and changed by ``change``, as written."""
    out = io.BytesIO()
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(chart, box=BOX)
        change(package.chart(added.part))
        package.save_to(out)
    with zipfile.ZipFile(out) as z:
        return _one_line(z.read(added.part).decode())


def _same(ours: str, excel: str) -> bool:
    return _RANDOM.sub(r"\1\2", ours) == _RANDOM.sub(r"\1\2", excel)


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize("position", ["r", "b", "t", "l"])
def test_a_legend_is_added_as_excel_adds_it(folder, position):
    ours = _changed(xlio.chart_template("barChart"), lambda c: c.set_legend(position))
    assert _same(ours, _excel("chart_features", folder, f"legend_{position}"))


@pytest.mark.parametrize("folder", ["windows", ""])
def test_a_legend_is_removed_as_excel_removes_it(folder):
    seven = _excel("chart_template_series", folder, "barChart_col_7").encode()
    ours = _changed(seven.replace(b"\\r\\n", b"\r\n"), lambda c: c.set_legend(None))
    assert _same(ours, _excel("chart_features", folder, "legend_none"))


def test_a_legend_the_chart_has_changes_its_position_alone():
    seven = _excel("chart_template_series", "windows", "barChart_col_7").encode()
    seven = seven.replace(b"\\r\\n", b"\r\n")
    ours = _changed(seven, lambda c: c.set_legend("b"))
    assert ours == _one_line(seven.decode()).replace(
        '<c:legendPos val="r"/>', '<c:legendPos val="b"/>'
    )


@pytest.mark.parametrize(("position", "message"), [("x", "r, l, t, b")])
def test_a_position_not_written_is_refused(position, message):
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(xlio.chart_template("barChart"), box=BOX)
        with pytest.raises(ValueError, match=message):
            package.chart(added.part).set_legend(position)  # type: ignore[arg-type]


def _seven(folder: str = "windows") -> bytes:
    """Excel's clustered column chart of seven series, as saved (capture chart_template_series)."""
    xml = _excel("chart_template_series", folder, "barChart_col_7")
    return xml.replace("\\r\\n", "\r\n").encode()


@pytest.mark.parametrize("folder", ["windows", ""])
def test_a_legend_at_the_top_right_is_written_as_excel_writes_it(folder):
    ours = _changed(xlio.chart_template("barChart"), lambda c: c.set_legend("tr"))
    assert _same(ours, _excel("chart_features", folder, "legend_tr"))


@pytest.mark.parametrize("folder", ["windows", ""])
def test_a_title_is_removed_as_excel_removes_it(folder):
    ours = _changed(xlio.chart_template("barChart"), lambda c: c.set_title())
    assert _same(ours, _excel("chart_features", folder, "title_none"))


@pytest.mark.parametrize("folder", ["windows", ""])
def test_a_title_typed_is_written_as_excel_writes_it(folder):
    ours = _changed(_seven(folder), lambda c: c.set_title(text="Sales"))
    assert _same(ours, _excel("chart_features", folder, "title_text"))


@pytest.mark.parametrize("folder", ["windows", ""])
def test_a_title_of_a_cell_is_written_as_excel_writes_it_its_cache_given(folder):
    def change(chart):  # type: ignore[no-untyped-def]
        chart.set_title(reference="Data!$A$1")
        chart.set_cache("chart/title/tx", xlio.StrCache(1, (xlio.CachePoint(0, "Region"),)))

    assert _same(
        _changed(_seven(folder), change), _excel("chart_features", folder, "title_reference")
    )


@pytest.mark.parametrize(
    ("folder", "case", "settings"),
    [("windows", "grouping_stacked", {"grouping": "stacked", "gap_width": 150, "overlap": 100}),
     ("windows", "grouping_percent", {"grouping": "percentStacked", "gap_width": 150,
                                      "overlap": 100}),
     ("", "grouping_stacked", {"grouping": "stacked", "overlap": 100}),
     ("", "grouping_percent", {"grouping": "percentStacked", "overlap": 100})],
)  # fmt: skip
def test_a_grouping_is_written_as_excel_writes_it(folder, case, settings):
    """Windows inserts the stacked chart from the gallery (gap width 150); the Mac changes the
    clustered chart's type, keeping its gap width."""
    ours = _changed(_seven(folder), lambda c: c.set_group("chart/plotArea/barChart", **settings))
    assert _same(ours, _excel("chart_features", folder, case))


def test_a_title_place_or_value_not_written_is_refused():
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(xlio.chart_template("barChart"), box=BOX)
        chart = package.chart(added.part)
        with pytest.raises(ValueError, match="not recorded"):
            chart.set_title("chart/plotArea/valAx", text="Units")
        with pytest.raises(ValueError, match="not both"):
            chart.set_title(text="a", reference="Data!$A$1")


@pytest.mark.parametrize("case", ["barChart_col", "barChart_bar", "lineChart", "pieChart",
                                  "scatterChart"])  # fmt: skip
def test_the_look_rule_gives_excel_s_title_from_its_style_part(case):
    """The rule set_legend applies to a chart's own style part gives the title Excel wrote,
    from a style part of the values measured of the one Excel saved with the chart (capture
    chart_template)."""
    from capture import chart_template

    from xlio import _charts

    style = chart_template.measured_part(case, "xl/charts/style1.xml")
    sp, tx = _charts.styled(style, "title", _charts._LEGEND_BODY, "en-US")
    kind, _, bar_dir = case.partition("_")
    chart = xlio.chart_template(kind, bar_dir=bar_dir or "col").decode()  # type: ignore[arg-type]
    (title,) = re.findall(r"<c:title>.*?</c:title>", chart)
    assert sp.decode() in title
    assert tx.decode() in title
