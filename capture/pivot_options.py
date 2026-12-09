"""What Excel writes refreshing pivot tables whose values are shown as another value, whose fields
are subtotaled by functions, or whose items are sorted by a data field's values.

    uv run python -m capture.pivot_options write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_options read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_options mac                      # <suite>.tsv

Each case's base is one of nine pivot tables Excel for Windows built through the job format's
``pivot_table`` operation, kept as ``tests/files/pivot_options/<base>.xlsx`` (sheet ``Data``:
Region, Product, Year and Amount, three regions, four products, two years, with a combination
no record has, rows adding to 0, equal amounts, a negative and fractions; ``tie`` over records
whose sums tie, ``fx`` over amounts mixing text, logicals and blanks, ``fe`` over amounts holding
errors, ``ct`` and ``ctc`` over amounts of text; the table ``PT`` at ``Pivot!A3``): ``rc``, rows
Region and Product, columns Year, values Sum and Count of Amount; ``cc``, rows Product, columns
Region and Year, values Count and Sum of Amount; ``r1`` and ``c1``, the same axes with Sum of
Amount alone; ``tie``, as ``rc``; ``fx``, ``fe`` and ``ct``, as ``rc`` with six data fields;
``ctc``, a count alone. Each case changes the table's definition as Excel's settings write it: a
data field shown as another value (``showDataAs``, ``baseField``, ``baseItem``; the forms Excel
2010 added as an ``x14:dataField`` extension's ``pivotShowAs``), a field's subtotals by one
function or several (``defaultSubtotal="0"``, ``sumSubtotal="1"`` and the like, one
``<item t="sum"/>`` each), a field's subtotals below its groups (``subtotalTop="0"``), or a field
sorted by a data field's values (``sortType`` and ``autoSortScope``, at one item of a column
field too), the values field moved among the row or column fields (``dataOnRows``,
``dataPosition``), or a data field summarized by another function (``subtotal``). Each case is
opened, its pivot table refreshed (on Windows by the job's
``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case:
the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them, and
each cell's format resolved (``capture.pivot_formats.records``).
"""

from __future__ import annotations

import io
import re
import zipfile
from collections.abc import Callable
from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_formats, pivot_refresh, pivot_totals

SUITE = "pivot_options"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / "pivot_options"
FIELDS = ("Region", "Product", "Year", "Amount")
PREV, NEXT = 1048828, 1048829
"""``baseItem``'s previous and next item."""
X14 = frozenset(
    {
        "percentOfParentRow",
        "percentOfParentCol",
        "percentOfParent",
        "percentOfRunningTotal",
        "rankAscending",
        "rankDescending",
    }
)
"""The forms written as an ``x14:dataField`` extension's ``pivotShowAs``."""

# A case: its base and its changes. A change is one of
#   ("show", data field, form, base field or None, base item or None)
#   ("subtotals", field, functions as the items' t values, defaultSubtotal written as "0")
#   ("sum_beside_default", field): sumSubtotal="1" and its item, defaultSubtotal not written
#   ("sort", field, "ascending" or "descending", data field, (column field, item) or None)
#   ("bottom", field): subtotalTop="0", the field's subtotals below its groups
CASES: dict[str, tuple[str, list[tuple[Any, ...]]]] = {
    "of_total": ("rc", [("show", 0, "percentOfTotal", None, None)]),
    "of_row": ("rc", [("show", 0, "percentOfRow", None, None)]),
    "of_column": ("rc", [("show", 0, "percentOfCol", None, None)]),
    "of_region_1": ("rc", [("show", 0, "percent", "Region", 1)]),
    "of_product_prev": ("rc", [("show", 0, "percent", "Product", PREV)]),
    "of_product_next": ("rc", [("show", 0, "percent", "Product", NEXT)]),
    "of_year_0": ("rc", [("show", 0, "percent", "Year", 0)]),
    "diff_region_0": ("rc", [("show", 0, "difference", "Region", 0)]),
    "diff_year_prev": ("rc", [("show", 0, "difference", "Year", PREV)]),
    "pdiff_product_0": ("rc", [("show", 0, "percentDiff", "Product", 0)]),
    "pdiff_year_next": ("rc", [("show", 0, "percentDiff", "Year", NEXT)]),
    "run_product": ("rc", [("show", 0, "runTotal", "Product", None)]),
    "run_region": ("rc", [("show", 0, "runTotal", "Region", None)]),
    "run_year": ("rc", [("show", 0, "runTotal", "Year", None)]),
    "index": ("rc", [("show", 0, "index", None, None)]),
    "of_parent_row": ("rc", [("show", 0, "percentOfParentRow", None, None)]),
    "of_parent_col": ("rc", [("show", 0, "percentOfParentCol", None, None)]),
    "of_parent_region": ("rc", [("show", 0, "percentOfParent", "Region", None)]),
    "of_parent_product": ("rc", [("show", 0, "percentOfParent", "Product", None)]),
    "run_pct_product": ("rc", [("show", 0, "percentOfRunningTotal", "Product", None)]),
    "rank_up_product": ("rc", [("show", 0, "rankAscending", "Product", None)]),
    "rank_down_region": ("rc", [("show", 0, "rankDescending", "Region", None)]),
    "count_of_total": ("rc", [("show", 1, "percentOfTotal", None, None)]),
    "count_rank_product": ("rc", [("show", 1, "rankDescending", "Product", None)]),
    "cc_of_column": ("cc", [("show", 1, "percentOfCol", None, None)]),
    "cc_of_row": ("cc", [("show", 1, "percentOfRow", None, None)]),
    "cc_of_parent_col": ("cc", [("show", 1, "percentOfParentCol", None, None)]),
    "cc_of_year_0": ("cc", [("show", 1, "percent", "Year", 0)]),
    "cc_diff_region_prev": ("cc", [("show", 1, "difference", "Region", PREV)]),
    "cc_run_year": ("cc", [("show", 1, "runTotal", "Year", None)]),
    "cc_run_region": ("cc", [("show", 1, "runTotal", "Region", None)]),
    "cc_rank_year": ("cc", [("show", 1, "rankDescending", "Year", None)]),
    "sub_sum": ("rc", [("subtotals", "Region", ["sum"])]),
    "sub_three": ("rc", [("subtotals", "Region", ["countA", "avg", "max"])]),
    "sub_all": (
        "rc",
        [
            (
                "subtotals",
                "Region",
                [
                    "sum",
                    "countA",
                    "avg",
                    "max",
                    "min",
                    "product",
                    "count",
                    "stdDev",
                    "stdDevP",
                    "var",
                    "varP",
                ],
            )
        ],
    ),
    "sub_inner": ("rc", [("subtotals", "Product", ["sum"])]),
    "sub_inner_two": ("rc", [("subtotals", "Product", ["min", "max"])]),
    "sub_beside_default": ("rc", [("sum_beside_default", "Region")]),
    "cc_sub_sum": ("cc", [("subtotals", "Region", ["sum"])]),
    "cc_sub_two": ("cc", [("subtotals", "Region", ["sum", "avg"])]),
    "cc_sub_inner": ("cc", [("subtotals", "Year", ["sum"])]),
    "cc_sub_beside_default": ("cc", [("sum_beside_default", "Region")]),
    "sort_region_down": ("rc", [("sort", "Region", "descending", 0, None)]),
    "sort_region_up": ("rc", [("sort", "Region", "ascending", 0, None)]),
    "sort_product_down": ("rc", [("sort", "Product", "descending", 0, None)]),
    "sort_product_count": ("rc", [("sort", "Product", "ascending", 1, None)]),
    "sort_region_at_year": ("rc", [("sort", "Region", "descending", 0, ("Year", 1))]),
    "sort_both": (
        "rc",
        [("sort", "Region", "ascending", 0, None), ("sort", "Product", "descending", 0, None)],
    ),
    "cc_sort_region": ("cc", [("sort", "Region", "descending", 1, None)]),
    "cc_sort_product": ("cc", [("sort", "Product", "descending", 1, None)]),
    "sort_shown_as": (
        "rc",
        [("show", 0, "percentOfTotal", None, None), ("sort", "Product", "descending", 0, None)],
    ),
    "sub_and_show": (
        "rc",
        [("subtotals", "Region", ["sum", "max"]), ("show", 0, "percentOfTotal", None, None)],
    ),
    "b_run_region": ("r1", [("bottom", "Region"), ("show", 0, "runTotal", "Region", None)]),
    "b_diff_region_prev": (
        "r1",
        [("bottom", "Region"), ("show", 0, "difference", "Region", PREV)],
    ),
    "b_diff_region_0": ("r1", [("bottom", "Region"), ("show", 0, "difference", "Region", 0)]),
    "b_of_region_2": ("r1", [("bottom", "Region"), ("show", 0, "percent", "Region", 2)]),
    "b_pdiff_region_next": (
        "r1",
        [("bottom", "Region"), ("show", 0, "percentDiff", "Region", NEXT)],
    ),
    "b_parent_region": (
        "r1",
        [("bottom", "Region"), ("show", 0, "percentOfParent", "Region", None)],
    ),
    "b_parent_row": ("r1", [("bottom", "Region"), ("show", 0, "percentOfParentRow", None, None)]),
    "b_rank_region": ("r1", [("bottom", "Region"), ("show", 0, "rankAscending", "Region", None)]),
    "b_run_pct_region": (
        "r1",
        [("bottom", "Region"), ("show", 0, "percentOfRunningTotal", "Region", None)],
    ),
    "b_run_product": ("r1", [("bottom", "Region"), ("show", 0, "runTotal", "Product", None)]),
    "b_sub_sum": ("r1", [("bottom", "Region"), ("subtotals", "Region", ["sum"])]),
    "b_sub_run_region": (
        "r1",
        [("subtotals", "Region", ["sum", "max"]), ("show", 0, "runTotal", "Region", None)],
    ),
    "b_sub_of_region_0": (
        "r1",
        [("subtotals", "Region", ["sum", "max"]), ("show", 0, "percent", "Region", 0)],
    ),
    "b_sub_parent_row": (
        "r1",
        [("subtotals", "Region", ["sum", "min"]), ("show", 0, "percentOfParentRow", None, None)],
    ),
    "c1_run_region": ("c1", [("show", 0, "runTotal", "Region", None)]),
    "c1_of_region_0": ("c1", [("show", 0, "percent", "Region", 0)]),
    "c1_pdiff_region_prev": ("c1", [("show", 0, "percentDiff", "Region", PREV)]),
    "c1_rank_region": ("c1", [("show", 0, "rankDescending", "Region", None)]),
    "c1_parent_region": ("c1", [("show", 0, "percentOfParent", "Region", None)]),
    "c1_run_pct_region": ("c1", [("show", 0, "percentOfRunningTotal", "Region", None)]),
    "c1_parent_col": ("c1", [("show", 0, "percentOfParentCol", None, None)]),
    "c1_sub_inner": ("c1", [("subtotals", "Year", ["sum"])]),
    "c1_sub_inner_two": ("c1", [("subtotals", "Year", ["min", "max"])]),
    "c1_sort_region": ("c1", [("sort", "Region", "ascending", 0, None)]),
    "tie_up": ("tie", [("sort", "Product", "ascending", 0, None)]),
    "tie_down": ("tie", [("sort", "Product", "descending", 0, None)]),
    "tie_count_up": ("tie", [("sort", "Product", "ascending", 1, None)]),
    "tie_count_down": ("tie", [("sort", "Product", "descending", 1, None)]),
    "tie_region_up": ("tie", [("sort", "Region", "ascending", 0, None)]),
    "tie_region_down": ("tie", [("sort", "Region", "descending", 0, None)]),
    "tie_rank": ("tie", [("show", 0, "rankDescending", "Product", None)]),
    "sort_at_empty_down": ("rc", [("sort", "Product", "descending", 0, ("Year", 0))]),
    "sort_at_empty_up": ("rc", [("sort", "Product", "ascending", 0, ("Year", 0))]),
    "sort_by_rank": (
        "rc",
        [("show", 0, "rankAscending", "Product", None), ("sort", "Product", "descending", 0, None)],
    ),
    "sort_by_difference": (
        "rc",
        [("show", 0, "difference", "Region", 0), ("sort", "Region", "ascending", 0, None)],
    ),
    "cc_of_region_0": ("cc", [("show", 1, "percent", "Region", 0)]),
    "cc_diff_region_0": ("cc", [("show", 1, "difference", "Region", 0)]),
    "cc_pdiff_region_next": ("cc", [("show", 1, "percentDiff", "Region", NEXT)]),
    "cc_rank_region": ("cc", [("show", 1, "rankAscending", "Region", None)]),
    "cc_parent_region": ("cc", [("show", 1, "percentOfParent", "Region", None)]),
    "cc_run_pct_region": ("cc", [("show", 1, "percentOfRunningTotal", "Region", None)]),
    "cc_count_run_region": ("cc", [("show", 0, "runTotal", "Region", None)]),
    "v_rows_last": ("rc", [("values_at", "rows", 2)]),
    "v_rows_mid": ("rc", [("values_at", "rows", 1)]),
    "v_rows_last_inner": ("rc", [("values_at", "rows", 2), ("subtotals", "Product", ["sum"])]),
    "v_rows_mid_inner": ("rc", [("values_at", "rows", 1), ("subtotals", "Product", ["sum"])]),
    "v_rows_first_inner": ("rc", [("values_at", "rows", 0), ("subtotals", "Product", ["sum"])]),
    "v_rows_last_inner_two": (
        "rc",
        [("values_at", "rows", 2), ("subtotals", "Product", ["min", "max"])],
    ),
    "v_cols_first_inner": ("rc", [("values_at", "columns", 0), ("subtotals", "Product", ["sum"])]),
    "v_rows_last_outer": (
        "rc",
        [("values_at", "rows", 2), ("subtotals", "Region", ["sum", "max"])],
    ),
    "v_rows_mid_outer": ("rc", [("values_at", "rows", 1), ("subtotals", "Region", ["sum", "max"])]),
    "cv_cols_first_inner": ("cc", [("values_at", "columns", 0), ("subtotals", "Year", ["sum"])]),
    "cv_cols_mid_inner": ("cc", [("values_at", "columns", 1), ("subtotals", "Year", ["sum"])]),
    "cv_rows_inner": ("cc", [("values_at", "rows", 1), ("subtotals", "Year", ["sum"])]),
    "cv_rows_first_inner": ("cc", [("values_at", "rows", 0), ("subtotals", "Year", ["sum"])]),
    "cc_single_row_sub": ("cc", [("subtotals", "Product", ["sum"])]),
    "c1_single_row_sub": ("c1", [("subtotals", "Product", ["sum", "max"])]),
    "fx_plain": ("fx", []),
    "fx_functions": (
        "fx",
        [
            ("data_function", d, f)
            for d, f in enumerate(["product", "countNums", "stdDev", "stdDevp", "var", "varp"])
        ],
    ),
    "fe_plain": ("fe", []),
    "fe_functions": (
        "fe",
        [
            ("data_function", d, f)
            for d, f in enumerate(["product", "countNums", "stdDev", "stdDevp", "var", "varp"])
        ],
    ),
    "fe_sort_down": ("fe", [("sort", "Product", "descending", 0, None)]),
    "fe_sort_up": ("fe", [("sort", "Product", "ascending", 0, None)]),
    "fe_sort_region": ("fe", [("sort", "Region", "descending", 0, None)]),
    "fe_sort_at_year": ("fe", [("sort", "Region", "ascending", 0, ("Year", 0))]),
    "fe_of_total": ("fe", [("show", 0, "percentOfTotal", None, None)]),
    "fe_of_row": ("fe", [("show", 0, "percentOfRow", None, None)]),
    "fe_index": ("fe", [("show", 0, "index", None, None)]),
    "fe_of_parent_row": ("fe", [("show", 0, "percentOfParentRow", None, None)]),
    "fe_of_region_1": ("fe", [("show", 0, "percent", "Region", 1)]),
    "fe_diff_region_0": ("fe", [("show", 0, "difference", "Region", 0)]),
    "fe_pdiff_product_prev": ("fe", [("show", 0, "percentDiff", "Product", PREV)]),
    "fe_run_product": ("fe", [("show", 0, "runTotal", "Product", None)]),
    "fe_run_pct_region": ("fe", [("show", 0, "percentOfRunningTotal", "Region", None)]),
    "fe_rank_product": ("fe", [("show", 0, "rankDescending", "Product", None)]),
    "fe_parent_region": ("fe", [("show", 0, "percentOfParent", "Region", None)]),
    "run_pct_year": ("rc", [("show", 0, "percentOfRunningTotal", "Year", None)]),
    "sort_by_row_pct": (
        "rc",
        [("show", 0, "percentOfRow", None, None), ("sort", "Product", "descending", 0, None)],
    ),
    "sort_by_rank_region": (
        "rc",
        [("show", 0, "rankDescending", "Region", None), ("sort", "Region", "ascending", 0, None)],
    ),
    "sort_by_diff_prev": (
        "rc",
        [("show", 0, "difference", "Product", PREV), ("sort", "Product", "ascending", 0, None)],
    ),
    "ct_plain": ("ct", []),
    "ct_functions": (
        "ct",
        [
            ("data_function", d, f)
            for d, f in enumerate(["product", "countNums", "stdDev", "stdDevp", "var", "varp"])
        ],
    ),
    "ctc_plain": ("ctc", []),
    "sort_by_pct_prev": (
        "rc",
        [("show", 0, "percent", "Product", PREV), ("sort", "Product", "ascending", 0, None)],
    ),
    "sort_by_pdiff_next": (
        "rc",
        [("show", 0, "percentDiff", "Product", NEXT), ("sort", "Product", "descending", 0, None)],
    ),
    "sort_by_diff_fixed": (
        "rc",
        [("show", 0, "difference", "Product", 1), ("sort", "Product", "ascending", 0, None)],
    ),
    "sort_by_diff_other_prev": (
        "rc",
        [("show", 0, "difference", "Region", PREV), ("sort", "Product", "ascending", 0, None)],
    ),
}

_ATTRIBUTE = {
    "sum": "sumSubtotal",
    "countA": "countASubtotal",
    "avg": "avgSubtotal",
    "max": "maxSubtotal",
    "min": "minSubtotal",
    "product": "productSubtotal",
    "count": "countSubtotal",
    "stdDev": "stdDevSubtotal",
    "stdDevP": "stdDevPSubtotal",
    "var": "varSubtotal",
    "varP": "varPSubtotal",
}
"""An item's ``t`` and the pivot field's attribute that turns its subtotal on."""


def patch(xml: str, changes: list[tuple[Any, ...]]) -> str:
    """The definition with ``changes`` made (``CASES``)."""
    for change in changes:
        kind, *args = change
        if kind == "show":
            xml = _data_field(xml, *args)
        elif kind == "subtotals":
            name, functions = args
            xml = _pivot_field(xml, name, lambda e, f=functions: _subtotals(e, f, False))
        elif kind == "sum_beside_default":
            xml = _pivot_field(xml, args[0], lambda e: _subtotals(e, ["sum"], True))
        elif kind == "values_at":
            xml = _values_at(xml, *args)
        elif kind == "data_function":
            xml = _data_function(xml, *args)
        elif kind == "bottom":
            xml = _pivot_field(xml, args[0], _bottom)
        elif kind == "sort":
            name, direction, d, at = args
            xml = _pivot_field(xml, name, lambda e, a=(direction, d, at): _sort(e, *a))
        else:
            raise ValueError(kind)
    return xml


def _fields(xml: str) -> list[re.Match[str]]:
    block = re.search(r"<pivotFields\b.*?</pivotFields>", xml, re.S)
    assert block is not None
    found = list(re.finditer(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", block[0], re.S))
    assert len(found) == len(FIELDS), len(found)
    return found


def _pivot_field(xml: str, name: str, change: Callable[[str], str]) -> str:
    block = re.search(r"<pivotFields\b.*?</pivotFields>", xml, re.S)
    assert block is not None
    found = _fields(xml)
    m = found[FIELDS.index(name)]
    new = change(m[0])
    inner = block[0][: m.start()] + new + block[0][m.end() :]
    return xml[: block.start()] + inner + xml[block.end() :]


def _subtotals(element: str, functions: list[str], beside_default: bool) -> str:
    head = re.match(r"<pivotField\b[^>]*?(?=/?>)", element)
    assert head is not None
    attrs = re.sub(r'\s(defaultSubtotal|\w+Subtotal)="[^"]*"', "", head[0])
    added = "".join(f' {_ATTRIBUTE[f]}="1"' for f in functions)
    if not beside_default:
        added = ' defaultSubtotal="0"' + added
    element = attrs + added + element[head.end() :]
    items = "".join(f'<item t="{f}"/>' for f in functions)
    element, n = re.subn(r'<item t="default"/>', items, element)
    assert n == 1, element
    return re.sub(
        r'<items count="\d+">(.*?)</items>',
        lambda m: f'<items count="{m[1].count("<item ")}">{m[1]}</items>',
        element,
        flags=re.S,
    )


def _bottom(element: str) -> str:
    head = re.match(r"<pivotField\b[^>]*?(?=/?>)", element)
    assert head is not None
    attrs = re.sub(r'\ssubtotalTop="[^"]*"', "", head[0]) + ' subtotalTop="0"'
    return attrs + element[head.end() :]


def _sort(element: str, direction: str, d: int, at: tuple[str, int] | None) -> str:
    head = re.match(r"<pivotField\b[^>]*?(?=/?>)", element)
    assert head is not None
    attrs = re.sub(r'\ssortType="[^"]*"', "", head[0]) + f' sortType="{direction}"'
    element = attrs + element[head.end() :]
    refs = f'<reference field="4294967294" count="1" selected="0"><x v="{d}"/></reference>'
    count = 1
    if at is not None:
        field, item = at
        refs += (
            f'<reference field="{FIELDS.index(field)}" count="1" selected="0">'
            f'<x v="{item}"/></reference>'
        )
        count = 2
    scope = (
        '<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0">'
        f'<references count="{count}">{refs}</references></pivotArea></autoSortScope>'
    )
    element, n = re.subn(r"</items>", "</items>" + scope, element)
    assert n == 1, element
    return element


def _values_at(xml: str, axis: str, position: int) -> str:
    """The values field moved to ``position`` among the row or column fields (``dataOnRows``,
    ``dataPosition``), the row and column items one line each until the refresh."""
    fields = {}
    for tag in ("rowFields", "colFields"):
        m = re.search(rf"<{tag} count=\"\d+\">(.*?)</{tag}>", xml, re.S)
        fields[tag] = re.findall(r'<field x="(-?\d+)"/>', m[1]) if m else []
        if m:
            xml = xml[: m.start()] + f"<{tag}/>" + xml[m.end() :]
        elif tag == "colFields":
            xml = xml.replace("</rowFields>", "</rowFields><colFields/>", 1)
        fields[tag] = [x for x in fields[tag] if x != "-2"]
    target = "rowFields" if axis == "rows" else "colFields"
    fields[target].insert(position, "-2")
    for tag, xs in fields.items():
        body = "".join(f'<field x="{x}"/>' for x in xs)
        xml = xml.replace(f"<{tag}/>", f'<{tag} count="{len(xs)}">{body}</{tag}>' if xs else "")
    for tag in ("rowItems", "colItems"):  # one line each: the refresh lays them out anew
        xml = re.sub(rf"<{tag}\b.*?</{tag}>", f'<{tag} count="1"><i/></{tag}>', xml, flags=re.S)
    head = re.search(r"<pivotTableDefinition\b[^>]*>", xml)
    assert head is not None
    attrs = re.sub(r'\s(dataOnRows|dataPosition)="[^"]*"', "", head[0][:-1])
    if axis == "rows":
        attrs += ' dataOnRows="1"'
    if position < len(fields[target]) - 1:
        attrs += f' dataPosition="{position}"'
    return xml[: head.start()] + attrs + ">" + xml[head.end() :]


def _data_function(xml: str, d: int, function: str) -> str:
    """Data field ``d`` summarized by ``function``, the file's name (``subtotal``)."""
    found = list(re.finditer(r"<dataField\b[^>]*?(?=/?>)", xml))
    m = found[d]
    attrs = re.sub(r'\ssubtotal="[^"]*"', "", m[0])
    if function != "sum":
        attrs += f' subtotal="{function}"'
    return xml[: m.start()] + attrs + xml[m.end() :]


def _data_field(xml: str, d: int, form: str, base_field: str | None, base_item: int | None) -> str:
    found = list(re.finditer(r"<dataField\b[^>]*?(?:/>|>.*?</dataField>)", xml, re.S))
    m = found[d]
    head = re.match(r"<dataField\b[^>]*?(?=/?>)", m[0])
    assert head is not None
    attrs = re.sub(r'\s(showDataAs|baseField|baseItem)="[^"]*"', "", head[0])
    if form not in X14:
        attrs += f' showDataAs="{form}"'
    attrs += f' baseField="{FIELDS.index(base_field) if base_field else 0}"'
    attrs += f' baseItem="{0 if base_item is None else base_item}"'
    if form in X14:
        new = (
            f'{attrs}><extLst><ext uri="{{E15A36E0-9728-4e99-A89B-3F7291B0FE68}}" '
            'xmlns:x14="http://schemas.microsoft.com/office/spreadsheetml/2009/9/main">'
            f'<x14:dataField pivotShowAs="{form}"/></ext></extLst></dataField>'
        )
    else:
        new = attrs + "/>"
    return xml[: m.start()] + new + xml[m.end() :]


def _base(case: str) -> bytes:
    """The template of ``case``'s base with its changes made in the pivot table's definition."""
    base, changes = CASES[case]
    out = io.BytesIO()
    with zipfile.ZipFile(FILES / f"{base}.xlsx") as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                body = patch(body.decode("utf-8"), changes).encode("utf-8")
            dst.writestr(info, body)
    return out.getvalue()


def records(data: bytes) -> list[list[str]]:
    """The pivot parts and cells (``capture/pivot_refresh.py``), and the cells resolved."""
    return pivot_refresh.records(data) + pivot_formats.records(data)


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [{"op": "refresh_pivot", "pivot": "PT"}] for case in CASES}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose pivot table shows values as another value, subtotals "
        "fields by functions or sorts items by values, refresh the pivot table and save an "
        ".xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_options.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_options.py from a table Excel built), refreshes the pivot table",
        "  (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_options.py", method, job, result, _steps(),
                          records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_options.tsv``."""
    method = (
        "each case's base (written by capture/pivot_options.py from a table Excel for Windows "
        "built) opened, the pivot table refreshed through AppleScript (refresh table), and an "
        ".xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_options.py", list(CASES), _base,
                                      lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
