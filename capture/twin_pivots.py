"""The sources of ``capture/binary_twins.py pivots``: pivot tables, slicers and timelines.

Each is a workbook of ``tests/files`` that Excel saved for another capture, opened and saved again.
Together they hold every element, attribute and choice that the pivot tables, caches, slicers and
timelines of the committed workbooks hold, each kind of capture at least once, and caches that
several pivot tables share. What none of them holds is written into one of them (``EDITED``): each
option of a pivot table, a field, a cache and a slicer, in files of which each option is in another
set, so that no two can be taken for one another; and formulas that name fields and items every way.
"""

from __future__ import annotations

import functools
import re
import shutil
from collections.abc import Callable, Sequence
from pathlib import Path

from capture.probe import CAPTURES
from capture.twin_layouts import rewrite
from capture.twin_table_slicers import table_slicers

COMMITTED = CAPTURES.parent / "files"
ALONE = ("pivot_set_filters",)
"""Workbooks that stand in ``tests/files`` itself."""
FOLDERS = {
    "pivot_bare": "page",
    "pivot_build_options": (
        "empty_off.before error_text.before fn_stdev.before fn_stdevp.before fn_var.before "
        "fn_varp.before merge.before repeat_labels.before"
    ),
    "pivot_calc": "win2_w_show win3_h_rc",
    "pivot_calc_edits": "item_add_shared.before",
    "pivot_calc_items": (
        "a_page c_cnum c_prod c_subfn s_col s_diff s_index s_parent s_rank v_sort_rc"
    ),
    "pivot_captions": "column_property grand_property row_property",
    "pivot_chart_unlink": "nest",
    "pivot_combos": "nest_col.after",
    "pivot_conditions": "two",
    "pivot_conditions_selected": "alone",
    "pivot_conditions_written": "beside",
    "pivot_field_moves": "filters one settings tabular values",
    "pivot_formats": "o_bot_item whole",
    "pivot_formats_columns": "win1_cv_c_both_nox",
    "pivot_formats_rows": "d0_v__rpvy_tn d1_r__rvp_o l0_p__vrpS_c l0_rs__rvy_o pg_v__pgrv_c",
    "pivot_functions": "average.after",
    "pivot_group": "numbers_fixed.grouped",
    "pivot_grouped_slicers": "timeline_years.1",
    "pivot_header_labels": "cmp_all_not.before",
    "pivot_items_gone": "page",
    "pivot_join": "dressed",
    "pivot_label_formats": "date_columns",
    "pivot_layouts": "columns.built",
    "pivot_null_string": "x.before zero.before",
    "pivot_off_base": "percent_difference",
    "pivot_off_refresh": "button",
    "pivot_options": "ct tie",
    "pivot_pages": "page.after",
    "pivot_refresh": "order.after",
    "pivot_regions": "blank_compact flags_off_compact no_headers_compact pages_over",
    "pivot_regroup": "dates",
    "pivot_slicer_edits": "add_beside_choice.before",
    "pivot_slicer_filters": "label.before",
    "pivot_slicer_states": "dates_gone.before",
    "pivot_slicers": (
        "copied.before label_other.before page.before timeline_beside.before timeline_none.before"
    ),
    "pivot_spill": "column.after",
    "pivot_three_fields": "columns_compact.before",
    "pivot_two_filters": "label_top.before",
    "pivot_ungrouped": "blank_days by_hand filter_numbers",
}
"""A folder of ``tests/files`` -> the workbooks taken from it."""


def _saved(source: Path) -> Callable[[Path], None]:
    def copy(path: Path) -> None:
        shutil.copyfile(source, path)

    return copy


def _case(folder: str, name: str) -> str:
    return f"{folder.removeprefix('pivot_')}-{name}".replace(".", "_")


TABLE, CACHE = "xl/pivotTables/pivotTable1.xml", "xl/pivotCache/pivotCacheDefinition1.xml"
SLICER_CACHE, SLICER = "xl/slicerCaches/slicerCache1.xml", "xl/slicers/slicer1.xml"
VIEW = (
    'showItems="0"', 'editData="1"', 'disableFieldList="1"', 'showCalcMbrs="0"',
    'visualTotals="0"', 'showMultipleLabel="0"', 'showDataDropDown="0"', 'showDrill="0"',
    'printDrill="1"', 'showMemberPropertyTips="0"', 'showDataTips="0"', 'enableWizard="0"',
    'enableDrill="0"', 'enableFieldProperties="0"', 'preserveFormatting="0"',
    'subtotalHiddenItems="1"', 'fieldPrintTitles="1"', 'showDropZones="0"', 'showEmptyRow="1"',
    'showEmptyCol="1"', 'showHeaders="0"', 'compact="0"', 'outline="1"', 'outlineData="1"',
    'compactData="0"', 'published="1"', 'gridDropZones="1"', 'immersive="0"',
    'asteriskTotals="1"', 'fieldListSortAscending="1"', 'customListSort="0"', 'mergeItem="1"',
    'pageOverThenDown="1"', 'rowGrandTotals="0"', 'colGrandTotals="0"', 'showError="1"',
    'showMissing="0"', 'tag="A tag"', 'grandTotalCaption="All"', 'errorCaption="bad"',
    'missingCaption="none"', 'rowHeaderCaption="Rows"', 'colHeaderCaption="Columns"',
    'pageWrap="3"', 'chartFormat="7"',
)  # fmt: skip
"""Options of a pivot table, each other than what a file without it says."""
FIELD = (
    'showDropDowns="0"', 'hiddenLevel="1"', 'allDrilled="1"', 'outline="0"', 'subtotalTop="0"',
    'dragToRow="0"', 'dragToCol="0"', 'multipleItemSelectionAllowed="1"', 'dragToPage="0"',
    'dragToData="0"', 'dragOff="0"', 'insertBlankRow="1"', 'insertPageBreak="1"',
    'hideNewItems="1"', 'includeNewItemsInFilter="1"', 'dataSourceSort="1"',
    'nonAutoSortDefault="1"', 'serverField="1"', 'measureFilter="1"', 'compact="0"',
    'autoShow="1" itemPageCount="3" rankBy="0"', 'autoShow="1" topAutoShow="0"',
    'subtotalCaption="? in all"', 'name="Another"', 'showPropCell="1"', 'showPropTip="1"',
    'showPropAsCaption="1"', 'defaultAttributeDrillState="1"', 'uniqueMemberProperty="Member"',
    'numFmtId="4"',
)  # fmt: skip
"""Options of a pivot field, one or two to a field."""
KEPT = (
    'saveData="1"', 'optimizeMemory="1"', 'enableRefresh="0"', 'backgroundQuery="1"',
    'missingItemsLimit="0"', 'upgradeOnRefresh="1"', 'supportSubquery="1"',
    'supportAdvancedDrill="1"', 'invalid="1"',
)  # fmt: skip
"""Options of a cache."""
_ROWS = "calc_items/c_subfn"  # a pivot table of ten fields, two of them on rows
_SLICED = "slicers/page.before"


def _edited(base: str, **changes: Callable[[str], str]) -> Callable[[Path], None]:
    """The workbook ``base`` with parts of it changed: ``table``, ``cache``, ``sheet``, ..."""
    names = {"table": TABLE, "cache": CACHE, "slicer_cache": SLICER_CACHE, "slicer": SLICER,
             "sheet": "xl/worksheets/sheet2.xml", "book": "xl/workbook.xml"}  # fmt: skip

    def make(path: Path) -> None:
        shutil.copyfile(COMMITTED / f"pivot_{base}.xlsx", path)
        rewrite(path, {names[key]: change for key, change in changes.items()})

    return make


def _with(element: str, given: Sequence[str]) -> Callable[[str], str]:
    """A change that gives the first ``element`` these attributes, in place of its own."""

    def change(text: str) -> str:
        found = re.search(rf"<{element}\b[^>]*?(?=/?>)", text)
        assert found is not None
        tag = found[0]
        for attribute in " ".join(given).split('" '):
            tag = re.sub(rf' {attribute.partition("=")[0]}="[^"]*"', "", tag)
        return text.replace(found[0], f"{tag} {' '.join(given)}" if given else tag, 1)

    return change


def _coded(options: Sequence[str], place: int) -> list[str]:
    """The options whose number, from 1, has the bit ``place``."""
    return [option for k, option in enumerate(options, 1) if k >> place & 1]


def _swapped(*pairs: tuple[str, str]) -> Callable[[str], str]:
    def change(text: str) -> str:
        for old, new in pairs:
            assert old in text, old
            text = text.replace(old, new)
        return text

    return change


_SELECTED = (
    '<sheetView workbookViewId="0"><pivotSelection {}><pivotArea type="data" outline="0" '
    'collapsedLevelsAreSubtotals="1" fieldPosition="0"/></pivotSelection></sheetView>'
)
_CONSOLIDATED = (
    '<cacheSource type="consolidation"><consolidation autoPage="0"><pages count="1">'
    '<page count="2"><pageItem name="One"/><pageItem name="Two"/></page></pages>'
    '<rangeSets count="2"><rangeSet i1="0" ref="A1:J7" sheet="Data"/>'
    '<rangeSet i1="1" ref="A7:J13" sheet="Data"/></rangeSets></consolidation></cacheSource>'
)

EDITED: dict[str, Callable[[Path], None]] = {
    **{f"view_{k}": _edited(_ROWS, table=_with("pivotTableDefinition", _coded(VIEW, k)))
       for k in range(6)},
    **{f"cache_{k}": _edited(_ROWS, cache=_with("pivotCacheDefinition", _coded(KEPT, k)))
       for k in (0, 3)},
    "cache_unsaved": _edited(_ROWS, cache=_with("pivotCacheDefinition", ['saveData="0"'])),
    "cache_on_load": _edited(_ROWS, cache=_with("pivotCacheDefinition", ['refreshOnLoad="1"'])),
    "cache_auto": _edited(_ROWS, cache=_swapped(("<extLst>",
        '<extLst><ext uri="{DA1E1B2C-A1EE-400B-A0BD-712935E3C959}" xmlns:xlpar='
        '"http://schemas.microsoft.com/office/spreadsheetml/2024/pivotAutoRefresh">'
        "<xlpar:autoRefresh>1</xlpar:autoRefresh></ext>"))),
    "consolidated": _edited(_ROWS, cache=lambda text: re.sub(
        "<cacheSource.*</cacheSource>", _CONSOLIDATED, text)),
    "source_name": _edited(_ROWS, cache=lambda text: re.sub(
        "<worksheetSource[^>]*>", '<worksheetSource name="Source_x0041_"/>', text)),
    "dates_1904": _edited("regroup/dates", book=lambda text: re.sub(
        r"<workbookPr\b", '<workbookPr date1904="1"', text)),
    # formulas: positions, relative positions, names that need quotes, items in another order
    **{f"names_{name.rpartition('/')[2]}": _saved(COMMITTED / f"pivot_{name}.xlsx") for name in (
        "calc_items/a_chain", "calc_items/a_pos", "calc_items/a_qnorm", "calc_items/numbers",
        "calc_items/u_pm", "calc_items/u_q", "calc_items/c_off_plus", "join/calculated",
        "calc/win1_s_fn")},
    "names_items": _edited("calc_items/a_pos", cache=_swapped(
        ('v="East"', 'v="New York"'), ('v="North"', 'v="It\'s"'), ('v="West"', 'v="1st"'),
        ("Region[+1]", "Region['New York']+Region['It''s']"), ("Region[-2]", "Region['1st']"))),
    "names_words": _edited("calc_items/a_pos", cache=_swapped(
        ('v="East"', 'v="a.b"'), ('v="North"', 'v="TRUE"'), ('v="West"', 'v="A1"'),
        ("Region[+1]", "Region['a.b']+Region['TRUE']"), ("Region[-2]", "Region['A1']"))),
    "names_letters": _edited("calc_items/a_pos", cache=_swapped(
        ('v="East"', 'v="\u00c9t\u00e9"'), ('v="North"', 'v="a_b"'), ('v="West"', 'v="_c"'),
        ("Region[+1]", "Region['\u00c9t\u00e9']+Region[a_b]"), ("Region[-2]", "Region[_c]"))),
    "names_fields": _edited("calc/win2_w_show", cache=_swapped(
        ('name="Price"', 'name="It\'s"'),
        ("Price*Qty", "'It''s'*'Unit Price'"))),
    "names_fields_more": _edited("calc/win2_w_show", cache=_swapped(
        ('name="Price"', 'name="1st"'), ('name="Qty"', 'name="a.b"'),
        ('name="Sales"', 'name="B2"'), ('name="Zero"', 'name="a_b"'),
        ("Price*Qty", "'1st'*'a.b'+'B2'-a_b"))),
    # items of every kind, and what a data field shows
    **{f"item_{name}": _edited(_ROWS, cache=_swapped((
        '<sharedItems count="3"><s v="East"/>', f'<sharedItems {flags} count="3">{item}')))
       for name, flags, item in (
        ("bool", 'containsMixedTypes="1"', '<b v="1"/>'),
        ("bool_gone", 'containsMixedTypes="1"', '<b v="0" u="1"/>'),
        ("error", 'containsMixedTypes="1"', '<e v="#N/A"/>'),
        ("blank_gone", 'containsBlank="1"', '<m u="1"/>'),
        ("number_gone", 'containsMixedTypes="1" containsNumber="1" minValue="0.5" maxValue="0.5"',
         '<n v="0.5" u="1"/>'),
        ("date_gone", 'containsDate="1" containsMixedTypes="1" minDate="2024-02-03T04:05:06" '
         'maxDate="2024-02-03T04:05:06"', '<d v="2024-02-03T04:05:06" u="1"/>'),
    )},
    "items_long": _edited(_ROWS, cache=_swapped(
        ('<sharedItems count="3"><s v="East"/>',
         f'<sharedItems count="3" longText="1"><s v="{"long " * 60}"/>'))),
    "items_numbers": _edited(_ROWS, cache=_swapped(
        ('<sharedItems count="3"><s v="East"/><s v="North"/><s v="West"/>',
         '<sharedItems containsSemiMixedTypes="0" containsString="0" containsNumber="1" '
         'minValue="-0.1" maxValue="74.99" count="3"><n v="-0.1"/><n v="1.1"/><n v="74.99"/>'))),
    **{f"shown_{name}": _edited("calc_items/s_rank", table=lambda text, name=name: re.sub(
        'pivotShowAs="[^"]*"', f'pivotShowAs="{name}"', text)) for name in (
        "percentOfParentRow", "percentOfParentCol", "percentOfParent", "percentOfRunningTotal",
        "rankAscending")},
    **{f"by_{by}": _edited("group/dates_7.grouped", cache=lambda text, by=by: text.replace(
        'groupBy="days"', f'groupBy="{by}"').replace(' groupInterval="7"', "")) for by in (
        "seconds", "minutes", "hours")},
    "format_blank": _edited("formats/whole", table=_with("format", ['action="blank"'])),
    "selected_label": _edited(_ROWS, sheet=_swapped(('<sheetView workbookViewId="0"/>',
        _SELECTED.format('pane="topLeft" showHeader="1" label="1" axis="axisRow" activeRow="3" '
                         'previousRow="3" click="1" r:id="rId1"')
        .replace('type="data"', 'dataOnly="0" labelOnly="1"')))),
    "slicer_shown": _edited(_SLICED, slicer=_with("slicer", [
        'columnCount="2"', 'showCaption="0"', 'startItem="1"', 'style="SlicerStyleDark2"'])),
    "slicer_down": _edited(_SLICED, slicer_cache=_with("tabular", [
        'sortOrder="descending"', 'crossFilter="none"'])),
    "slicer_lists": _edited(_SLICED, slicer_cache=_with("tabular", [
        'customListSort="0"', 'crossFilter="showItemsWithNoData"'])),
    "slicer_missing": _edited(_SLICED, slicer_cache=_with("tabular", ['showMissing="0"'])),
    "slicer_hides": _edited(_SLICED, slicer_cache=_swapped(("</data>",
        '</data><extLst><x:ext uri="{470722E0-AACD-4C17-9CDC-17EF765DBC7E}" '
        'xmlns:x15="http://schemas.microsoft.com/office/spreadsheetml/2010/11/main">'
        "<x15:slicerCacheHideItemsWithNoData/></x:ext></extLst>"))),
}  # fmt: skip


def _each(
    base: str, part: str, change: Callable[[Sequence[str]], Callable[[str], str]]
) -> Callable[[Path, Sequence[str]], None]:
    """A source made with some of its options, for those Excel refuses to be left out."""
    return lambda path, options: _edited(base, **{part: change(options)})(path)


def _to_fields(options: Sequence[str]) -> Callable[[str], str]:
    """Each option given to a field of its own."""

    def change(text: str) -> str:
        left = iter(options)

        def one(found: re.Match[str]) -> str:
            option = next(left, "")
            return _with("pivotField", [option])(found[0]) if option else found[0]

        return re.sub(r"<pivotField\b[^>]*>", one, text)

    return change


def _to_cache_fields(options: Sequence[str]) -> Callable[[str], str]:
    def change(text: str) -> str:
        for name, option in zip(("Price", "Qty", "Sales", "Zero"), options, strict=False):
            text = text.replace(f'name="{name}" ', f'name="{name}" {option} ')
        return text

    return change


def _to_x14(options: Sequence[str]) -> Callable[[str], str]:
    return lambda text: text.replace(
        "<x14:pivotTableDefinition ", f"<x14:pivotTableDefinition {' '.join(options)} "
    )


def _to_layout(options: Sequence[str]) -> Callable[[str], str]:
    return lambda text: text.replace(
        "<xpdl:pivotTableDefinition16", f"<xpdl:pivotTableDefinition16 {' '.join(options)}"
    )


LISTED: dict[str, tuple[Callable[[Path, Sequence[str]], None], list[str]]] = {
    **{f"fields_{k}": (_each(_ROWS, "table", _to_fields), list(FIELD[10 * k : 10 * k + 10]))
       for k in range(3)},
    "cache_options": (
        _each(_ROWS, "cache", lambda options: _with("pivotCacheDefinition", options)), list(KEPT)),
    "cache_fields": (_each(_ROWS, "cache", _to_cache_fields), [
        'uniqueList="0"', 'caption="How many"', 'sqlType="4"', 'serverField="1"']),
    "described": (_each(_ROWS, "table", _to_x14), [
        'altText="A title"', 'altTextSummary="What it shows"']),
    "described_more": (_each(_ROWS, "table", _to_x14), [
        'altTextSummary="A summary alone"', 'fillDownLabelsDefault="1"', 'enableEdit="1"',
        'visualTotalsForSets="1"', 'calculatedMembersInFilters="1"', 'autoApply="1"']),
    "new_fields": (_each(_ROWS, "table", _to_layout), [
        'EnabledSubtotalsDefault="0"', 'InsertBlankRowDefault="1"']),
    "new_fields_top": (_each(_ROWS, "table", _to_layout), ['SubtotalsOnTopDefault="0"']),
    "styled": (_each(_ROWS, "table", lambda options: _with("pivotTableDefinition", options)), [
        'autoFormatId="4"', 'applyNumberFormats="1"', 'applyFontFormats="1"',
        'pageStyle="Normal"']),
    "styled_more": (
        _each(_ROWS, "table", lambda options: _with("pivotTableDefinition", options)), [
        'applyBorderFormats="1"', 'applyPatternFormats="1"', 'applyFontFormats="1"',
        'pivotTableStyle="Normal"']),
    "styled_last": (
        _each(_ROWS, "table", lambda options: _with("pivotTableDefinition", options)), [
        'applyAlignmentFormats="1"', 'applyPatternFormats="1"', 'applyWidthHeightFormats="0"',
        'vacatedStyle="Normal"']),
    "slicer_locked": (_each(_SLICED, "slicer", lambda options: _with("slicer", options)), [
        'lockedPosition="1"', 'level="1"']),
}  # fmt: skip
"""Sources of options, those Excel refuses left out one by one."""


SOURCES: dict[str, Callable[[Path], None]] = (
    {name.removeprefix("pivot_"): _saved(COMMITTED / f"{name}.xlsx") for name in ALONE}
    | {
        _case(folder, name): _saved(COMMITTED / folder / f"{name}.xlsx")
        for folder, names in FOLDERS.items()
        for name in names.split()
    }
    | EDITED
    | {name: functools.partial(make, options=options) for name, (make, options) in LISTED.items()}
    | {"table_slicers": table_slicers}
)
