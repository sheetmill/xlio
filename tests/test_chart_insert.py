"""Insert > Chart's forms beyond its templates: a doughnut's hole, a pie's rings, the axis."""

from __future__ import annotations

import io
import re
import zipfile

import pytest
from capture.clear_ops import _one_line

import xlio
import xlio.edit
from tests.test_chart_add import BOOK, BOX
from tests.test_chart_setters import _changed, _excel, _same

_DOUGHNUT = "chart/plotArea/doughnutChart"


@pytest.mark.parametrize("hole", [10, 50, 90])
def test_a_doughnut_takes_a_hole_of_ten_to_ninety_percent(hole):
    def change(c):  # type: ignore[no-untyped-def]
        c.set_group(_DOUGHNUT, hole_size=hole)

    written = _changed(xlio.chart_template("doughnutChart"), change)
    assert written.count("<c:holeSize ") == 1
    assert f'<c:holeSize val="{hole}"/>' in written


@pytest.mark.parametrize("hole", [9, 91, 0, True, 50.0])
def test_a_hole_outside_ten_to_ninety_is_refused(hole):
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(xlio.chart_template("doughnutChart"), box=BOX)
        with pytest.raises(ValueError, match="10 to 90"):
            package.chart(added.part).set_group(_DOUGHNUT, hole_size=hole)


def test_a_hole_for_a_pie_is_refused_when_written():
    with xlio.edit.open(BOOK) as package:
        added = package.sheet("One").add_chart(xlio.chart_template("pieChart"), box=BOX)
        package.chart(added.part).set_group("chart/plotArea/pieChart", hole_size=50)
        with pytest.raises(KeyError, match="holeSize"):
            package.save_to(io.BytesIO())


def _inserted(tmp_path, kind, cells, *, hole=None):  # type: ignore[no-untyped-def]
    """Chart part ``kind`` made over ``cells`` of the capture's base as Excel's Insert > Chart
    makes it: the template, a series per column after the first, their data and caches."""
    from capture.chart_insert_axis import base

    path = tmp_path / "base.xlsx"
    pytest.importorskip("xlsxwriter")  # the capture's base is built with it
    path.write_bytes(base())
    first, last = cells.split(":")
    top, bottom = int(first[1:]), int(last[1:])
    columns = range(ord(first[0]) - 64, ord(last[0]) - 64 + 1)
    with xlio.open(path) as book:
        cells_by = {(c.row, c.column): c.value for c in book["Data"].cells()}
    out = io.BytesIO()
    with xlio.edit.open(path) as package:
        added = package.sheet("Data").add_chart(xlio.chart_template(kind), box=BOX)
        chart = package.chart(added.part)
        group = f"chart/plotArea/{kind}"
        places = [f"{group}/ser"] + [chart.add_series(group) for _ in columns[2:]]
        rows = range(top + 1, bottom + 1)
        letter = first[0]
        for ser, column in zip(places, columns[1:], strict=True):
            col = chr(64 + column)
            name = cells_by[(top, column)]
            chart.set_data(f"{ser}/tx", "strRef", reference=f"Data!${col}${top}",
                           cache=_str([name]))  # fmt: skip
            chart.set_data(f"{ser}/cat", "strRef",
                           reference=f"Data!${letter}${top + 1}:${letter}${bottom}",
                           cache=_str([cells_by[(r, columns[0])] for r in rows]))  # fmt: skip
            chart.set_data(f"{ser}/val", "numRef",
                           reference=f"Data!${col}${top + 1}:${col}${bottom}",
                           cache=_num([cells_by[(r, column)] for r in rows]))  # fmt: skip
        if hole is not None:
            chart.set_group(group, hole_size=hole)
        package.save_to(out)
    with zipfile.ZipFile(out) as z:
        return _one_line(z.read(added.part).decode())


def _str(values):  # type: ignore[no-untyped-def]
    return xlio.StrCache(len(values), tuple(
        xlio.CachePoint(k, str(v), None, None) for k, v in enumerate(values)))  # fmt: skip


def _num(values):  # type: ignore[no-untyped-def]
    return xlio.NumCache("General", len(values), tuple(
        xlio.CachePoint(k, f"{v:g}", float(v), None) for k, v in enumerate(values)))  # fmt: skip


@pytest.mark.parametrize(("folder", "platform"), [("windows", "windows"), ("", "mac")])
@pytest.mark.parametrize(
    ("case", "kind"), [("pie_rings", "pieChart"), ("doughnut_rings", "doughnutChart")]
)
def test_a_pie_or_doughnut_of_two_series_is_colored_ring_by_ring(tmp_path, folder, platform,
                                                                 case, kind):  # fmt: skip
    """Capture chart_insert_axis: ten points of two series, each ring colored point by point
    (accent1 to accent6, then each at 60%), as Excel inserts them. The Mac's doughnut is a pie
    given the type: its hole is 50, and the type took the automatic title of a chart of several
    series away."""
    mac_doughnut = (platform, kind) == ("mac", "doughnutChart")
    ours = _inserted(tmp_path, kind, "A55:C65", hole=50 if mac_doughnut else None)
    excel = _excel("chart_insert_axis", folder, case)
    if mac_doughnut:
        assert "<c:title>" in ours
        assert "<c:title>" not in excel
        ours = re.sub(r"<c:title>.*?</c:title>", "", ours, count=1)
    assert ours.count("<c:dPt>") == excel.count("<c:dPt>") == 20
    assert _same(ours, excel)


_KINDS = {"column": ("barChart", "col"), "bar": ("barChart", "bar"), "line": ("lineChart", "col"),
          "area": ("areaChart", "col"), "stock": ("stockChart", "col"),
          "radar": ("radarChart", "col"), "pie": ("pieChart", "col"),
          "doughnut": ("doughnutChart", "col"), "scatter": ("scatterChart", "col")}  # fmt: skip


def chart_xml(element: str, bar_dir: str) -> str:
    return xlio.chart_template(element, bar_dir=bar_dir).decode()  # type: ignore[arg-type]


def _from_excel(
    kind: str, excel: str, grouping: str | None = None, book: object = BOOK, sheet: str = "One"
) -> str:
    """Excel's inserted chart made by xlio: the template, a series for each of Excel's with its
    name, categories and values (references and caches as Excel saved them), the category axis
    set as inserted."""
    from xlio._charts import read_chart

    element, bar_dir = _KINDS[kind]
    whole = excel.replace("\\r", "\r").replace("\\n", "\n").replace("\\t", "\t")
    stored = read_chart(whole.encode(), "xl/charts/chart1.xml", 10**6)
    (group,) = stored.groups
    out = io.BytesIO()
    with xlio.edit.open(book) as package:  # type: ignore[arg-type]
        added = package.sheet(sheet).add_chart(
            xlio.chart_template(element, bar_dir=bar_dir),  # type: ignore[arg-type]
            box=BOX,
        )
        chart = package.chart(added.part)
        place = f"chart/plotArea/{element}"
        held = len(read_chart(xlio.chart_template(element, bar_dir=bar_dir),  # type: ignore[arg-type]
                              "t", 10**6).groups[0].series)  # fmt: skip
        places = [f"{place}/ser" if k == 0 else f"{place}/ser[{k}]" for k in range(held)]
        places += [chart.add_series(place) for _ in range(len(group.series) - held)]
        for ser in places[len(group.series) :]:
            chart.remove_series(ser)
        for ser, series in zip(places, group.series, strict=False):
            fields = (("xVal", series.x_val), ("yVal", series.y_val)) if kind == "scatter" else (
                ("cat", series.cat), ("val", series.val))  # fmt: skip
            for field, data in (("tx", series.tx), *fields):
                if data is None:
                    chart.remove_data(f"{ser}/{field}")
                elif data.type == "v":
                    chart.set_data(f"{ser}/{field}", "v", text=data.text)
                else:
                    chart.set_data(f"{ser}/{field}", data.type, reference=data.reference,
                                   cache=data.cache)  # type: ignore[arg-type]  # fmt: skip
        axis = next((a for a in ("catAx", "dateAx") if f"<c:{a}>" in chart_xml(element, bar_dir)),
                    None)  # fmt: skip
        if axis is not None:
            chart.set_inserted_axis(f"chart/plotArea/{axis}")
        if group.hole_size is not None and f'holeSize val="{group.hole_size}"' not in chart_xml(
            element, bar_dir
        ):  # the Mac's doughnut is a pie given the type: its hole is 50
            chart.set_group(place, hole_size=group.hole_size)
        if grouping is not None:
            chart.set_group(f"chart/plotArea/{element}", grouping=grouping)
        if "<c:legend>" in whole and "<c:legend>" not in _one_line(chart_xml(element, bar_dir)):
            chart.set_legend(re.search(r'<c:legendPos val="(\w+)"', whole)[1])  # type: ignore[index,arg-type]
        package.save_to(out)
    with zipfile.ZipFile(out) as z:
        return _one_line(z.read(added.part).decode())


def _axis_cases(suite: str) -> list[tuple[str, str, str]]:
    from capture.chart_insert_axis import cases

    return [(folder, suite, case) for folder in ("windows", "") for case in cases(suite)
            if case.partition("_")[0] in _KINDS and not case.endswith(("_aptos", "_rings"))
            and case != "stock_numbers_headed"
            and case != "line_stock"]  # fmt: skip


_SUITES = (
    "chart_insert_axis",
    "chart_insert_units",
    "chart_insert_gaps",
    "chart_insert_more",
    "chart_insert_bare",
)


@pytest.mark.parametrize(("folder", "suite", "case"), [c for s in _SUITES for c in _axis_cases(s)])
def test_the_category_axis_is_built_from_the_categories_as_excel_inserts_it(folder, suite, case):
    """Captures chart_insert_axis, chart_insert_units, chart_insert_gaps, chart_insert_more and
    chart_insert_bare: each chart part whole, against Excel's."""
    excel = _excel(suite, folder, case)
    ours = _from_excel(case.partition("_")[0], excel)
    assert _same(ours, excel), case


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize("case", ["area_percent", "area_percent_dates"])
def test_a_100_percent_stacked_area_is_the_area_chart_made_percent_stacked(folder, case):
    """Capture chart_insert_percent: Insert > Chart's 100% stacked area, whole, against the area
    template given the grouping (its value axis in percent), over text and over dates."""
    excel = _excel("chart_insert_percent", folder, case)
    ours = _from_excel("area", excel, grouping="percentStacked")
    assert 'formatCode="0%"' in ours
    assert _same(ours, excel), case


@pytest.mark.parametrize("folder", ["windows", ""])
def test_excel_refuses_a_stock_chart_whose_numbers_it_takes_as_a_fourth_series(folder):
    """Capture chart_insert_bare: four columns of numbers under a header row, the first taken as a
    series, make no stock chart on either platform (Windows' Information box; the Mac saves
    none)."""
    from tests.test_pivot_refresh import CAPTURES, _rows

    rows = _rows(CAPTURES / folder / "chart_insert_bare.tsv", "stock_numbers_headed")
    if folder:
        assert rows[0][0] == "refused"
        assert "Information" in rows[0][2]
    assert not any(r[1] == "xl/charts/chart1.xml" for r in rows if len(r) > 1)


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize("case", ["pie_values_only", "doughnut_values_only", "pie_one_column",
                                  "doughnut_one_column"])  # fmt: skip
def test_a_pie_legend_of_points_without_labels_states_left_to_right(folder, case):
    """Capture chart_insert_bare: Excel writes rtl="0" in the legend's paragraph of a pie or
    doughnut without categories, and so does a chart the package adds."""
    excel = _excel("chart_insert_bare", folder, case)
    ours = _from_excel(case.partition("_")[0], excel)
    assert excel.count('<a:pPr rtl="0">') == ours.count('<a:pPr rtl="0">') == 1


_TEMPLATE_KINDS = {
    "barChart_col": "column", "barChart_bar": "bar", "lineChart": "line", "pieChart": "pie",
    "scatterChart": "scatter", "areaChart": "area", "doughnutChart": "doughnut",
    "radarChart": "radar", "stockChart": "stock",
}  # fmt: skip


def _version_cases() -> list[tuple[str, str]]:
    from capture.chart_theme_version import cases

    return [(folder, case) for folder in ("windows", "") for case in cases()]


@pytest.mark.parametrize(("folder", "case"), _version_cases())
def test_hidden_series_lines_are_as_wide_as_the_theme_version_makes_them(tmp_path, folder, case):
    """Capture chart_theme_version: each of the nine kinds over a workbook of each theme version,
    or none (its theme deciding), whole against Excel's: a stock or scatter chart's hidden series
    lines move with the version, the rest stay."""
    from capture.chart_theme_version import base, cases

    kind, version, theme = cases()[case]
    path = tmp_path / "base.xlsx"
    pytest.importorskip("xlsxwriter")  # the capture's base is built with it
    path.write_bytes(base(version, theme))
    excel = _excel("chart_theme_version", folder, case)
    ours = _from_excel(_TEMPLATE_KINDS[kind], excel, book=path, sheet="Data")
    assert _same(ours, excel), case


@pytest.mark.parametrize(
    ("version", "width"),
    [(100000, 28575), (124226, 28575), (160000, 28575), (166925, 19050), (180000, 19050),
     (202300, 38100), (300000, 38100)],
)  # fmt: skip
def test_a_version_no_capture_covers_takes_the_nearest_measured_below(version, width):
    """xlio's rule, not measured: the nearest measured version below; below 124226, 124226's."""
    from xlio._charts import hidden_line_width

    assert hidden_line_width(version, None) == width


def test_without_a_version_or_a_theme_the_line_is_the_2007_themes():
    from xlio._charts import hidden_line_width

    assert hidden_line_width(None, None) == 28575
    theme = b'<a:theme><a:lnStyleLst><a:ln w="6350"/></a:lnStyleLst></a:theme>'
    assert hidden_line_width(None, theme) == 19050  # three times the first: xlio's rule there


@pytest.mark.parametrize("folder", ["windows", ""])
@pytest.mark.parametrize("kind", ["stockChart", "scatterChart"])
def test_the_2013_theme_gives_three_times_its_first_line_style(tmp_path, folder, kind):
    """Capture chart_theme_2013: without a version, over the "Office 2013 - 2022 Theme" (its line
    styles as the capture records them), Excel hides the series lines 19050 wide on both
    platforms; whole against Excel's part where Excel for Mac's copy of the theme is installed to
    rebuild the base."""
    from capture.chart_theme_version import THEME_2013, base

    case = f"{kind}_none_office2013"
    excel = _excel("chart_theme_2013", folder, case)
    assert re.findall(r'<a:ln w="(\d+)" cap="rnd"><a:noFill/>', excel) == (
        ["19050"] * (3 if kind == "stockChart" else 1)
    )
    if not THEME_2013.exists():
        pytest.skip("Excel for Mac's Office 2013 - 2022 theme is not installed here")
    path = tmp_path / "base.xlsx"
    pytest.importorskip("xlsxwriter")  # the capture's base is built with it
    path.write_bytes(base("none", "office2013"))
    ours = _from_excel(_TEMPLATE_KINDS[kind], excel, book=path, sheet="Data")
    assert _same(ours, excel), case


def _theme_cases() -> list[tuple[str, str, str]]:
    from capture.chart_theme_version import SUITE_2013, SUITE_LINES, cases

    return [(folder, suite, case) for suite in (SUITE_2013, SUITE_LINES)
            for folder in ("windows", "") for case in cases(suite)]  # fmt: skip


@pytest.mark.parametrize(("folder", "suite", "case"), _theme_cases())
def test_without_a_version_the_hidden_line_is_three_times_the_themes_first_line_style(
    folder, suite, case
):
    """Captures chart_theme_2013 and chart_theme_lines: each case records its base's theme
    measured (its line styles' widths, and its SHA-256); the width Excel hides the series lines
    at is three times the first, over the 2007, the 2013 to 2022 and the 2023 themes and each of
    the swaps of their line styles."""
    from tests.test_pivot_refresh import CAPTURES, _rows
    from xlio._charts import hidden_line_width

    rows = _rows(CAPTURES / folder / f"{suite}.tsv", case)
    (widths,) = [r[2] for r in rows if r[:2] == ["theme", "lnStyleLst"]]
    (part,) = [r[2] for r in rows if r[:2] == ["part", "xl/charts/chart1.xml"]]
    excel = set(re.findall(r'<a:ln w="(\d+)" cap="rnd"><a:noFill/>', part))
    styles = "".join(f'<a:ln w="{w}"/>' for w in widths.split())
    width = hidden_line_width(None, f"<a:lnStyleLst>{styles}</a:lnStyleLst>".encode())
    assert excel == {str(width)}
    assert width == 3 * int(widths.split()[0])
