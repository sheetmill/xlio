"""The sources of ``capture/binary_twins.py pivots``: pivot tables, slicers and timelines.

Each is a workbook of ``tests/files`` that Excel saved for another capture, opened and saved again.
Together they hold every element, attribute and choice that the pivot tables, caches, slicers and
timelines of the committed workbooks hold, each kind of capture at least once, and caches that
several pivot tables share.
"""

from __future__ import annotations

import shutil
from collections.abc import Callable
from pathlib import Path

from capture.probe import CAPTURES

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


SOURCES: dict[str, Callable[[Path], None]] = {
    name.removeprefix("pivot_"): _saved(COMMITTED / f"{name}.xlsx") for name in ALONE
} | {
    _case(folder, name): _saved(COMMITTED / folder / f"{name}.xlsx")
    for folder, names in FOLDERS.items()
    for name in names.split()
}
