"""Charts a file already holds, changed as Excel changes them.

Captures of xlcraft (https://github.com/sheetmill/xlcraft), copied unchanged by
``capture/sibling_captures.py``: ``chart_change_excel_mac.xlsx``, a workbook Excel for Mac saved,
its charts formatted and without style parts, and the changed chart's part per case, by the
object model on the Mac and by the ribbon on Windows.
"""

from __future__ import annotations

import io
import re
from pathlib import Path

import pytest

import xlio
import xlio.edit
from tests.test_chart_add import STYLE, _parts
from tests.test_pivot_refresh import CAPTURES, _rows

COPIED = CAPTURES / "xlcraft"
BOOK = Path(__file__).parent / "files" / "xlcraft" / "chart_change_excel_mac.xlsx"
_BAR = "chart/plotArea/barChart"
_LINE, _SCATTER = "chart/plotArea/lineChart", "chart/plotArea/scatterChart"
_CAT, _VAL = "chart/plotArea/catAx", "chart/plotArea/valAx"
_UNIQUE = re.compile(r'(<c16:uniqueId val=")[^"]*')


def _excel(name: str, case: str) -> tuple[str, str]:
    """The chart the case changes, and its part as Excel saved it."""
    for line in (COPIED / name).read_text("utf-8").split("\n"):
        row = line.split("\t")
        if row[0] == case:
            assert row[2] == "part", row[:3]
            return row[1], row[3]
    raise AssertionError(case)


def _one_line(xml: str) -> str:
    return _UNIQUE.sub(r"\1", re.sub(r"\r?\n", " ", xml))


def _changed(name: str, change, style: bytes | None = None) -> str:  # type: ignore[no-untyped-def]
    """The part of the stored chart ``name`` as written after ``change``."""
    out = io.BytesIO()
    with xlio.open(BOOK) as book:
        (part,) = [c.part for s in book.sheets for c in s.charts if c.frame.name == name]
    with xlio.edit.open(BOOK) as package:
        if style is not None:
            package.add("xl/charts/style1.xml", style, "application/vnd.ms-office.chartstyle+xml")
            kind = "http://schemas.microsoft.com/office/2011/relationships/chartStyle"
            package.relate(part, "xl/charts/style1.xml", kind)
        change(package.chart(part))
        package.save_to(out)
    return _one_line(_parts(out.getvalue())[part].decode())


def _region(chart, where: str = "chart/title/tx") -> None:  # type: ignore[no-untyped-def]
    chart.set_title(reference="Data!$A$1")
    chart.set_cache(where, xlio.StrCache(1, (xlio.CachePoint(0, "Region"),)))


MAC = {
    "title_text": lambda c: c.set_title(text="Total"),
    "title_reference": _region,
    "title_none": lambda c: c.set_title(),
    "title_added": lambda c: c.set_title(text="Total"),
    "title_text_over_reference": lambda c: c.set_title(text="Total"),
    "auto_title_text": lambda c: c.set_title(text="Total"),
    "auto_title_reference": _region,
    "legend_added": lambda c: c.set_legend("r"),
    "legend_top_right": lambda c: c.set_legend("tr"),
    "grid_minor_on": lambda c: c.set_axis(_VAL, minor_gridlines=True),
    "grid_category_on": lambda c: c.set_axis(_CAT, major_gridlines=True),
    "val_title": lambda c: c.set_title(_VAL, text="Units"),
    "val_reversed": lambda c: c.set_axis(_VAL, reversed=True),
    "val_number_format": lambda c: c.set_axis(_VAL, number_format="0.0"),
    "cat_reversed": lambda c: c.set_axis(_CAT, reversed=True),
    "cat_reversed_off": lambda c: c.set_axis(_CAT, reversed=False),
    "bars_reversed": lambda c: c.set_axis(_CAT, reversed=True),
    "vary_colors": lambda c: c.set_group(_BAR, vary_colors=True),
    "gap_width": lambda c: c.set_group(_BAR, gap_width=50),
    "overlap": lambda c: c.set_group(_BAR, overlap=20),
    "stacked": lambda c: c.set_group(_BAR, grouping="stacked", overlap=100),
    "percent_stacked": lambda c: c.set_group(_BAR, grouping="percentStacked", overlap=100),
    "bars_stacked": lambda c: c.set_group(_BAR, grouping="stacked", overlap=100),
    "cat_text": lambda c: c.set_axis(_CAT, kind="text"),
    "cat_date": lambda c: c.set_axis(_CAT, kind="date"),
    "val_min": lambda c: c.set_axis(_VAL, min=5),
    "val_max": lambda c: c.set_axis(_VAL, max=40),
    "val_min_fixed": lambda c: c.set_axis(_VAL, min=2),
    "val_units": lambda c: c.set_axis(_VAL, major_unit=10, minor_unit=2.5),
    "val_deleted": lambda c: c.set_axis(_VAL, deleted=True),
    "x_bounds": lambda c: c.set_axis(_VAL, min=5, max=50),
    "markers_one": lambda c: c.set_series(f"{_LINE}/ser", marker="circle"),
    "markers_line_none": lambda c: c.set_series(f"{_LINE}/ser", marker="none"),
    "markers_none": lambda c: c.set_series(f"{_SCATTER}/ser", marker="none"),
    "smooth_one": lambda c: c.set_series(f"{_SCATTER}/ser", smooth=True),
}
WINDOWS = {
    "ribbon_title_none": lambda c: c.set_title(),
    "ribbon_legend_added": lambda c: c.set_legend("r"),
    "ribbon_legend_top": lambda c: c.set_legend("t"),
    "ribbon_legend_none": lambda c: c.set_legend(None),
    "ribbon_grid_minor_on": lambda c: c.set_axis(_VAL, minor_gridlines=True),
    "ribbon_grid_category_on": lambda c: c.set_axis(_CAT, major_gridlines=True),
    "ribbon_grid_major_off": lambda c: c.set_axis(_VAL, major_gridlines=False),
    "ribbon_labels_added": lambda c: c.set_data_labels(_BAR, show_val=True, position="outEnd"),
    "ribbon_labels_none": lambda c: c.set_data_labels(_BAR, show_val=False),
    "ribbon_labels_moved": lambda c: c.set_data_labels(_BAR, show_val=True, position="ctr"),
    "val_reversed": lambda c: c.set_axis(_VAL, reversed=True),
    "val_number_format": lambda c: c.set_axis(_VAL, number_format="0.0"),
    "cat_reversed": lambda c: c.set_axis(_CAT, reversed=True),
    "cat_reversed_off": lambda c: c.set_axis(_CAT, reversed=False),
    "cat_text": lambda c: c.set_axis(_CAT, kind="text"),
    "cat_date": lambda c: c.set_axis(_CAT, kind="date"),
    "val_min": lambda c: c.set_axis(_VAL, min=5),
    "val_max": lambda c: c.set_axis(_VAL, max=40),
    "val_min_fixed": lambda c: c.set_axis(_VAL, min=2),
    "val_units": lambda c: c.set_axis(_VAL, major_unit=10, minor_unit=2.5),
}


@pytest.mark.parametrize(
    ("name", "case", "change"),
    [("chart_change_mac.tsv", case, change) for case, change in MAC.items()]
    + [("windows/chart_change.tsv", case, change) for case, change in WINDOWS.items()],
)
def test_a_stored_chart_is_changed_as_excel_changes_it(name, case, change):
    chart, excel = _excel(name, case)
    assert _changed(chart, change) == _one_line(excel)


def test_a_series_added_has_no_look_as_excel_gives_it():
    chart, excel = _excel("chart_change_mac.tsv", "data_wider")

    def change(c) -> None:  # type: ignore[no-untyped-def]
        place = c.add_series(_BAR)
        assert place == f"{_BAR}/ser[2]"

    def forms(xml: str) -> list[str]:
        """Each series without its data."""
        found = re.findall(r"<c:ser>.*?</c:ser>", xml)
        return [re.sub(r"<c:(tx|cat|val)>.*?</c:\1>", r"<c:\1/>", ser) for ser in found]

    assert forms(_changed(chart, change)) == forms(_one_line(excel))


def test_an_order_set_again_moves_nothing():
    same = _changed("Columns", lambda c: None)
    assert _changed("Columns", lambda c: c.set_axis(_VAL, reversed=False)) == same


def test_an_added_title_s_place_and_look_by_the_chart_s_style_part():
    """With a style part the title is in the style's look; without one it is bare."""
    from capture import chart_template

    style = chart_template.measured_part("barChart_col", "xl/charts/style1.xml")
    bare = _changed("Bare", lambda c: c.set_title(reference="Data!$A$1"))
    assert ("<c:chart><c:title><c:tx><c:strRef><c:f>Data!$A$1</c:f></c:strRef></c:tx>"
            '<c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>') in bare  # fmt: skip
    looked = _changed("Bare", lambda c: c.set_title(text="Total"), style)
    assert '<a:defRPr sz="1400" b="0"' in looked
    assert looked.count("<c:title>") == 1


def test_an_axis_title_goes_and_changes_like_a_chart_s():
    def twice(c) -> None:  # type: ignore[no-untyped-def]
        c.set_title(_VAL, text="Units")
        c.set_title(_VAL)

    assert _changed("Columns", twice) == _changed("Columns", lambda c: None)


def test_a_title_in_several_pieces_is_refused_for_another_text():
    with xlio.open(BOOK) as book:
        (part,) = [c.part for s in book.sheets for c in s.charts if c.frame.name == "Columns"]
    with xlio.edit.open(BOOK) as package:
        data = package.read(part)
        run = re.search(rb"<a:r>.*?</a:r>", data, re.S)
        assert run is not None
        package.set(part, data.replace(run[0], run[0] * 2, 1))
        package.chart(part).set_title(text="Total")
        with pytest.raises(ValueError, match="typed in 2 pieces"):
            package.save_to(io.BytesIO())


def test_a_style_part_not_recorded_still_refuses_a_look():
    other = STYLE.replace(b'id="201"', b'id="297"')
    with pytest.raises(ValueError, match="style 297"):
        _changed("Columns", lambda c: c.set_axis(_VAL, minor_gridlines=True), other)


_AUTO_CASES = {
    "val_bounds_auto": lambda c: c.set_axis(_VAL, min="auto", max="auto"),
    "val_units_auto": lambda c: c.set_axis(_VAL, major_unit="auto", minor_unit="auto"),
    "val_log": lambda c: c.set_axis(_VAL, log_base=10),
    "series_removed": lambda c: c.remove_series(f"{_BAR}/ser[1]"),
    "series_first_removed": lambda c: c.remove_series(f"{_BAR}/ser"),
    "data_narrower": lambda c: c.remove_series(f"{_BAR}/ser[1]"),
    "series_color": lambda c: c.set_series(f"{_BAR}/ser[1]", color="FF0000"),
}


@pytest.mark.parametrize("case", list(_AUTO_CASES))
def test_a_setting_or_series_goes_as_excel_takes_it_away(case):
    chart, excel = _excel("chart_change_mac.tsv", case)
    assert _changed(chart, _AUTO_CASES[case]) == _one_line(excel)


def test_automatic_settings_take_back_what_was_set_and_leave_the_rest():
    def there_and_back(c) -> None:  # type: ignore[no-untyped-def]
        c.set_axis(_VAL, log_base=2, min=1)
        c.remove_series(f"{_BAR}/ser[1]")  # writes the changes waiting
        c.set_axis(_VAL, log_base="auto", min="auto")

    assert _changed("Columns", there_and_back) == _changed(
        "Columns", lambda c: c.remove_series(f"{_BAR}/ser[1]")
    )
    assert _changed("Columns", lambda c: c.set_axis(_VAL, min="auto")) == _changed(
        "Columns", lambda c: None
    )


def test_changes_made_before_a_removal_reach_the_series_they_named():
    def change(c) -> None:  # type: ignore[no-untyped-def]
        c.set_series(f"{_BAR}/ser[1]", color="00FF00")
        c.remove_series(f"{_BAR}/ser")
        c.set_data(f"{_BAR}/ser/tx", "v", text="Left")

    xml = _changed("Columns", change)
    (series,) = re.findall(r"<c:ser>.*?</c:ser>", xml)
    assert '<c:idx val="1"/><c:order val="0"/><c:tx><c:v>Left</c:v></c:tx>' in series
    assert '<a:srgbClr val="00FF00"/>' in series


@pytest.mark.parametrize(
    ("chart", "change", "error", "message"),
    [("Bare", lambda c: c.remove_series(f"{_BAR}/ser"), ValueError, "only series"),
     ("Columns", lambda c: c.remove_series(f"{_BAR}/ser[7]"), KeyError, "no series"),
     ("Columns", lambda c: c.set_axis(_CAT, log_base=10), ValueError, "a value axis"),
     ("Columns", lambda c: c.set_axis(_VAL, log_base=1), ValueError, "2 to 1000"),
     ("Columns", lambda c: c.set_axis(_VAL, crosses="max"), ValueError, "is auto"),
     ("Columns", lambda c: c.set_axis(_VAL, major_tick_mark="both"), ValueError, "none, out"),
     ("Columns", lambda c: c.set_series(f"{_BAR}/ser", color="red"), ValueError, "RRGGBB"),
     ("Lines", lambda c: c.set_series(f"{_LINE}/ser", color="FF0000"), ValueError, "has a line")],
)  # fmt: skip
def test_a_change_excel_was_not_recorded_making_is_refused(chart, change, error, message):
    with pytest.raises(error, match=message):
        _changed(chart, change)


def _names(data: bytes) -> list[str]:
    with xlio.open(io.BytesIO(data)) as book:
        return [c.frame.name for c in book["Data"].charts]


def test_a_chart_is_removed_with_its_parts_the_others_kept():
    _, left = next(
        (line.split("\t")[1], line.split("\t")[3].split())
        for line in (COPIED / "chart_change_mac.tsv").read_text("utf-8").split("\n")
        if line.startswith("deleted\t")
    )
    out = io.BytesIO()
    with xlio.open(BOOK) as book:
        (part,) = [c.part for c in book["Data"].charts if c.frame.name == "Columns"]
    with xlio.edit.open(BOOK) as package:
        package.chart(part).set_legend("b")  # goes with the chart
        package.sheet("Data").remove_chart("columns")
        with pytest.raises(KeyError, match="no chart named"):
            package.sheet("Data").remove_chart("Columns")
        package.save_to(out)
    assert _names(out.getvalue()) == left
    before, after = _parts(BOOK), _parts(out.getvalue())
    assert set(before) - set(after) == {part}
    number = part.rpartition("/")[2].encode()
    assert number not in after["xl/drawings/_rels/drawing1.xml.rels"]
    assert number not in after["[Content_Types].xml"]


def test_the_last_chart_takes_the_drawing_and_one_added_goes_with_its_own_parts():
    from tests.test_chart_add import BOOK as PLAIN
    from tests.test_chart_add import BOX, CHART, COLORS

    out, again = io.BytesIO(), io.BytesIO()
    with xlio.edit.open(PLAIN) as package:
        sheet = package.sheet("One")
        sheet.add_chart(CHART, box=BOX, name="Kept", style=STYLE, colors=COLORS)
        sheet.add_chart(CHART, box=BOX, name="Gone", style=STYLE, colors=COLORS)
        sheet.remove_chart("Gone")
        package.save_to(out)
    assert {n for n in _parts(out.getvalue()) if "charts/" in n} == {
        "xl/charts/chart1.xml", "xl/charts/style1.xml", "xl/charts/colors1.xml",
        "xl/charts/_rels/chart1.xml.rels"}  # fmt: skip
    out.seek(0)
    with xlio.edit.open(out) as package:
        package.sheet("One").remove_chart("Kept")
        package.save_to(again)
    parts = _parts(again.getvalue())
    assert not [n for n in parts if re.search(r"charts/|drawings/", n)]
    assert b"<drawing" not in parts["xl/worksheets/sheet1.xml"]


def test_a_chart_removed_makes_room_for_another_in_the_same_edit():
    from tests.test_chart_add import BOX, CHART

    plain, out = io.BytesIO(), io.BytesIO()
    from tests.test_chart_add import BOOK as PLAIN

    with xlio.edit.open(PLAIN) as package:
        package.sheet("One").add_chart(CHART, box=BOX, name="Old")
        package.save_to(plain)
    plain.seek(0)
    with xlio.edit.open(plain) as package:
        package.sheet("One").remove_chart("Old")
        package.sheet("One").add_chart(CHART, box=BOX, name="New")
        package.save_to(out)
    with xlio.open(out) as book:
        assert [c.frame.name for c in book["One"].charts] == ["New"]


def test_two_charts_of_one_name_are_not_told_apart():
    from tests.test_chart_add import BOOK as PLAIN
    from tests.test_chart_add import BOX, CHART

    with xlio.edit.open(PLAIN) as package:
        sheet = package.sheet("One")
        for _ in range(2):
            sheet.add_chart(CHART, box=BOX, name="Twin")
        with pytest.raises(ValueError, match="two charts named"):
            sheet.remove_chart("Twin")


def test_a_chart_is_removed_by_its_part_where_two_have_one_name():
    from tests.test_chart_add import BOOK as PLAIN
    from tests.test_chart_add import BOX, CHART

    stored, out = io.BytesIO(), io.BytesIO()
    with xlio.edit.open(PLAIN) as package:
        sheet = package.sheet("One")
        first, second = (sheet.add_chart(CHART, box=BOX, name="Twin") for _ in range(2))
        third = sheet.add_chart(CHART, box=BOX, name="Twin")
        sheet.remove_chart(part=third.part)  # one this edit added
        package.save_to(stored)
    stored.seek(0)
    with xlio.edit.open(stored) as package:
        sheet = package.sheet("One")
        sheet.remove_chart(part=first.part)
        with pytest.raises(KeyError, match=f"no chart of part '{first.part}'"):
            sheet.remove_chart(part=first.part)
        for given in ({}, {"name": "Twin", "part": second.part}):
            with pytest.raises(TypeError, match="one of them"):
                sheet.remove_chart(**given)
        package.save_to(out)
    with xlio.open(out) as book:
        assert [(c.part, c.frame.id) for c in book["One"].charts] == [(second.part, second.id)]


def test_a_part_another_sheet_shows_is_not_removed():
    from tests.test_chart_add import BOOK as PLAIN
    from tests.test_chart_add import BOX, CHART

    with xlio.edit.open(PLAIN) as package:
        added = package.sheet("One").add_chart(CHART, box=BOX)
        other = next(s for s in package.sheet_names if s != "One")
        with pytest.raises(KeyError, match="no chart of part"):
            package.sheet(other).remove_chart(part=added.part)


@pytest.mark.parametrize("secondary", [False, True])
def test_insert_combo_s_form_has_no_crosses_on_its_first_axes(secondary):
    from tests.test_chart_setters import _changed as _added_chart
    from tests.test_chart_setters import _excel as _feature
    from tests.test_chart_setters import _plot_area
    from xlio import _charts

    two = _charts.with_series(xlio.chart_template("barChart"), "c", [_BAR], None)

    def change(c) -> None:  # type: ignore[no-untyped-def]
        group = c.add_group("lineChart", secondary=secondary)
        c.move_series(f"{_BAR}/ser[1]", group)
        c.set_group(_BAR, gap_width=150)
        c.set_axis(_CAT, crosses="auto")
        c.set_axis(_VAL, crosses="auto")
        if secondary:
            c.set_axis(f"{_VAL}[1]", major_tick_mark="none")
            c.set_axis(f"{_CAT}[1]", major_tick_mark="none")

    excel = _feature("chart_features", "windows", "combo_secondary" if secondary else "combo_line")
    ours = _plot_area(_added_chart(two, change))
    assert ours == _plot_area(excel)


_FORMAT_CASES = {
    "auto": (None, lambda c: c.set_series(f"{_BAR}/ser", color="auto")),
    "auto_bars": (None, lambda c: c.set_series(f"{_BAR}/ser", color="auto")),
    "outlined_auto": ("outlined_set", lambda c: c.set_series(f"{_BAR}/ser", color="auto")),
    "outlined_cells": ("outlined_set", lambda c: c.remove_format(f"{_BAR}/ser")),
    "line_cells": (None, lambda c: c.remove_format(f"{_LINE}/ser")),
    "scatter_cells": (None, lambda c: c.remove_format(f"{_SCATTER}/ser")),
    "pie_cells": (None, lambda c: c.remove_format("chart/plotArea/pieChart/ser")),
    "markers_cells": ("markers_set", lambda c: c.remove_format(f"{_LINE}/ser")),
    "labels_cells": (None, lambda c: c.remove_format(f"{_BAR}/ser")),
    "point_cells": ("point_set", lambda c: c.remove_format(f"{_BAR}/ser")),
    "trend_cells": ("trend_set", lambda c: c.remove_format(f"{_BAR}/ser")),
    "scatter_line_cells": ("scatter_line_set", lambda c: c.remove_format(f"{_SCATTER}/ser")),
    "cells_color": ("outlined_cells", lambda c: c.set_series(f"{_BAR}/ser", color="FF0000")),
}


def _recorded(case: str, folder: str = "") -> tuple[str, str]:
    """The chart a case of capture ``chart_format`` changes, and its part as Excel saved it."""
    (row,) = [r for r in _rows(CAPTURES / folder / "chart_format.tsv", case) if r[0] == "part"]
    return row[1], row[2].replace("\\r\\n", "\r\n")


_WINDOWS_CASES = {
    **_FORMAT_CASES,
    "series_cells": (None, lambda c: c.remove_format(f"{_BAR}/ser")),
}


@pytest.mark.parametrize(
    ("folder", "case"),
    [("", case) for case in _FORMAT_CASES]
    + [("windows", case) for case in _WINDOWS_CASES if case not in ("auto_bars", "cells_color")],
)
def test_a_series_formatting_goes_as_excel_takes_it_away(folder, case):
    """Each series compared without its data, which the cells cases change."""
    before, change = _WINDOWS_CASES[case]
    chart, excel = _recorded(case, folder)
    data = re.compile(r"<c:(tx|cat|val|xVal|yVal)>.*?</c:\1>")
    ours = _one_line(_formatted(before, chart, change))
    if folder:  # Excel for Windows writes the rest of the Mac's chart its own way
        ours, excel = (re.findall(r"<c:ser>.*?</c:ser>", x)[0] for x in (ours, _one_line(excel)))
    assert data.sub("", ours) == data.sub("", _one_line(excel))


def _formatted(before: str | None, chart: str, change) -> str:  # type: ignore[no-untyped-def]
    """The part of ``chart`` as written, from the workbook's or the Mac's recorded one."""
    with xlio.open(BOOK) as book:
        (part,) = [c.part for c in book["Data"].charts if c.frame.name == chart]
    out = io.BytesIO()
    with xlio.edit.open(BOOK) as package:
        if before is not None:
            package.set(part, _recorded(before)[1].encode())
        change(package.chart(part))
        package.save_to(out)
    return _parts(out.getvalue())[part].decode()


def test_the_shape_fill_menu_s_colors_replace_the_fill_alone():
    """On Windows a color of Format > Shape Fill; its own Automatic is the window color, which
    ``color="auto"`` does not write."""
    theme = '<a:schemeClr val="bg1"><a:lumMod val="85000"/></a:schemeClr>'
    for case, before in (("menu_color", None), ("cells_color", "outlined_cells")):
        chart, excel = _recorded(case, "windows")
        ours = _formatted(before, chart, lambda c: c.set_series(f"{_BAR}/ser", color="FF0000"))
        (mine, theirs) = (re.findall(r"<c:tx>.*?</c:tx>(<c:spPr>.*?</c:spPr>)", x)[0]
                          for x in (ours, excel))  # fmt: skip
        assert mine.replace('<a:srgbClr val="FF0000"/>', theme) == theirs
    assert '<a:sysClr val="window" lastClr="FFFFFF"/>' in _recorded("menu_auto", "windows")[1]


def test_a_fill_color_goes_first_in_a_look_without_a_fill():
    def change(c) -> None:  # type: ignore[no-untyped-def]
        c.set_series(f"{_BAR}/ser", color="auto")
        c.remove_series(f"{_BAR}/ser[1]")  # writes the changes waiting
        c.set_series(f"{_BAR}/ser", color=xlio.Color(theme=4))

    assert (
        '<c:spPr><a:solidFill><a:schemeClr val="accent1"/></a:solidFill><a:ln><a:noFill/></a:ln>'
        in _changed("Columns", change)
    )
