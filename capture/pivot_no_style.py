"""The borders Excel draws in the cells of a pivot table without a style.

    uv run python -m capture.pivot_no_style write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_no_style read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_no_style mac                      # <suite>.tsv

Each case's base is a table of another capture (``LAYOUTS``: the suite and its case, whose script
writes the base from a table Excel built), its style's name taken out of ``pivotTableStyleInfo``,
its cells without borders, and its own formats dropped but for the ``formats`` cases. Beside them:

- ``classic_*``: the same with "Classic PivotTable layout" (``gridDropZones="1"``);
- ``old_*``: the table as Excel 2002 and 2003 left theirs in workbooks saved on as .xlsx: the
  classic layout, no version but the cache's ``createdVersion="1"``, and black borders
  (``indexed="8"``) around every cell of the table;
- ``auto_*``: the same with one of those versions' table AutoFormats (``autoFormatId``) applied;
- ``boxed_*``: black borders around the cells of a table made today, with a style and without;
- ``set_*`` (Windows): a style set to none through the object model (``pivot_settings``), and
  ``built`` (Windows): a table made by the object model, its style then set to none.

Each case but the last two kinds is opened, its pivot table refreshed (on Windows by the job's
``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case: the
pivot parts, and each cell of sheet ``Pivot``: its value, its format's number format and flags, and
its borders' sides (``left thin rgb=FFABABAB; top thin indexed=65``).
"""

from __future__ import annotations

import importlib
import io
import re
import zipfile
from pathlib import Path

import xlio
from capture import apply_job, cli, pivot_options, pivot_refresh, pivot_totals

SUITE = "pivot_no_style"
_SEVERAL = ("first", "between", "last")
LAYOUTS: dict[str, list[str]] = {
    "pivot_formats_rows": [f"{form}_{place}_0" for form in (
        "compact", "menu", "outline", "outline_beside", "tabular", "tabular_own")
        for place in _SEVERAL]
        + [f"{form}_{place}_page_0" for form in ("menu", "tabular") for place in _SEVERAL],
    "pivot_formats_drawn": [f"{form}_{subtotals}_0" for form in ("cmp", "tab")
                            for subtotals in ("auto", "below", "none", "one", "two")],
    "pivot_outline": ["out", "out_bottom", "out_outer", "out_two", "out_nosub", "nodata",
                      "nodata_rows", "nodata_cols", "nodata_tab"],
    "pivot_page_columns": ["three_down_0", "two_down_1"],
    "pivot_layouts": ["columns", "columns_tab", "rows_values", "rows_values_tab",
                      "rows_values_nest_tab"],
    "pivot_layout_options": ["merge_tab", "merge_cmp", "merge_cols", "blank_cmp", "blank_tab",
                             "blank_inner"],
    "pivot_shapes": ["multi_two", "empty_none", "empty_values", "empty_values_two", "empty_pages",
                     "nest_compact"],
    "pivot_axis_formats": ["rows_topright", "rows_topright_tab", "two", "two_tab", "two_cc"],
    "pivot_tabular_functions": ["tab_sum_two_data", "tab_two", "tab_inner", "tab_inner_two"],
    "pivot_collapsed_formats": ["lab_east", "lab_east_tab"],
    "pivot_options": ["cc_of_column", "sub_three", "sub_inner_two", "cc_sub_two", "cc_sub_inner",
                      "c1_run_region", "c1_sub_inner_two", "v_rows_mid_inner",
                      "v_rows_first_inner", "v_cols_first_inner", "cv_cols_first_inner",
                      "cv_cols_mid_inner", "cv_rows_inner", "cv_rows_first_inner"],
    "pivot_tabular": ["basic", "nest", "nestcol", "agg", "nest_values"],
    "pivot_totals": ["rows_off", "rows_bottom", "columns_off", "columns_bottom", "row_grand_off",
                     "column_grand_off", "grand_off", "nest_grand_off"],
    "pivot_values_rows": ["two_cols", "two_cols_tab", "cols_mid", "cols_mid_tab"],
    "pivot_values_first": ["first", "first_tab", "first_nest", "first_nest_tab"],
    "pivot_more_layouts": ["blank_menu_between", "blank_outline_first", "blank_tabular_last",
                           "folded_menu_between", "folded_tabular_first", "folded_tabular_last",
                           "function_menu_between_2"],
}  # fmt: skip
_TABULAR = ["pivot_tabular:basic", "pivot_tabular:nest", "pivot_tabular:nestcol",
            "pivot_tabular:agg", "pivot_tabular:nest_values", "pivot_axis_formats:two_tab",
            "pivot_axis_formats:rows_topright_tab", "pivot_layouts:columns_tab",
            "pivot_layouts:rows_values_tab", "pivot_layouts:rows_values_nest_tab",
            "pivot_formats_drawn:tab_auto_0", "pivot_formats_drawn:tab_none_0",
            "pivot_tabular_functions:tab_two", "pivot_tabular_functions:tab_sum_two_data",
            "pivot_formats_rows:tabular_first_0", "pivot_formats_rows:tabular_between_page_0",
            "pivot_formats_rows:tabular_last_page_0", "pivot_values_rows:two_cols_tab",
            "pivot_values_rows:cols_mid_tab", "pivot_values_first:first_nest_tab",
            "pivot_layout_options:merge_tab", "pivot_layout_options:blank_tab"]  # fmt: skip
_FORMATS = [f"pivot_formats_drawn:{form}_{subtotals}_{n}" for form in ("cmp", "tab")
            for subtotals, n in (("auto", 1), ("none", 2), ("one", 3), ("below", 4))]  # fmt: skip
_OLD = ('createdVersion', 'updatedVersion', 'minRefreshableVersion')  # fmt: skip


def _cases() -> dict[str, tuple[str, str]]:
    """Each refreshed case: its kind and its base (``suite:case``)."""
    out = {}
    for suite, cases in LAYOUTS.items():
        for case in cases:
            out[f"{suite[6:]}_{case}"] = ("plain", f"{suite}:{case}")
    for kind, bases in (("classic", _TABULAR), ("old", _TABULAR), ("formats", _FORMATS)):
        for base in bases:
            out[f"{kind}_{base[6:].replace(':', '_')}"] = (kind, base)
    for number in (1, 3, 4, 14):
        out[f"auto_{number}"] = (f"auto {number}", "pivot_formats_drawn:tab_auto_0")
    out["auto_16_two"] = ("auto 16", "pivot_tabular:nest_values")
    out["boxed_style"] = ("boxed style", "pivot_formats_drawn:cmp_auto_0")
    out["boxed_none"] = ("boxed", "pivot_formats_drawn:cmp_auto_0")
    return out


CASES = _cases()
SET: dict[str, list[dict[str, object]]] = {
    "set_tab": [{"op": "pivot_settings", "pivot": "PT", "settings": [
        {"style": ""}, {"row_axis_layout": "tabular"}]}],
    "set_refreshed": [{"op": "pivot_settings", "pivot": "PT", "settings": [{"style": ""}]},
                      {"op": "refresh_pivot", "pivot": "PT"}],
    "set_back": [{"op": "pivot_settings", "pivot": "PT", "settings": [{"style": ""}]},
                 {"op": "pivot_settings", "pivot": "PT",
                  "settings": [{"style": "PivotStyleLight16"}]}],
    "built": [{"op": "pivot_table", "source": "Data!A1:D13", "destination": "Pivot!A40",
               "name": "Built", "rows": ["Region"], "columns": ["Year"],
               "values": [{"field": "Amount", "function": "sum"}]},
              {"op": "pivot_settings", "pivot": "Built", "settings": [{"style": ""}]}],
}  # fmt: skip
"""Windows' object model on ``pivot_options``' ``r1``."""


def _boxed(sheet: str, styles: str, ref: str) -> tuple[str, str]:
    """The sheet and styles with each stored cell of ``ref`` boxed in black."""
    count = len(re.findall(r"<border\b", re.search(r"<borders\b.*?</borders>", styles, re.S)[0]))  # type: ignore[index]
    side = "".join(f'<{s} style="thin"><color indexed="8"/></{s}>'
                   for s in ("left", "right", "top", "bottom"))  # fmt: skip
    styles = re.sub(r"<borders\b[^>]*>", "<borders>", styles, count=1)
    styles = styles.replace("</borders>", f"<border>{side}<diagonal/></border></borders>")
    block = re.search(r"<cellXfs\b[^>]*>(.*?)</cellXfs>", styles, re.S)
    assert block is not None
    xfs = re.findall(r"<xf\b[^>]*/>|<xf\b[^>]*>.*?</xf>", block[1], re.S)
    boxed = [re.sub(r'\bborderId="\d+"', f'borderId="{count}"', x, count=1) for x in xfs]
    boxed = [x.replace("<xf ", '<xf applyBorder="1" ', 1) for x in boxed]
    whole = "<cellXfs>" + "".join(xfs + boxed) + "</cellXfs>"
    styles = styles[: block.start()] + whole + styles[block.end() :]
    first, last = (ref.split(":") * 2)[:2]

    def place(cell: str) -> tuple[int, int]:
        m = re.fullmatch(r"([A-Z]+)(\d+)", cell)
        assert m is not None
        column = 0
        for c in m[1]:
            column = column * 26 + ord(c) - 64
        return int(m[2]), column

    (top, left), (bottom, right) = place(first), place(last)

    def box(m: re.Match[str]) -> str:
        row, column = place(m[1])
        if not (top <= row <= bottom and left <= column <= right):
            return m[0]
        style = re.search(r'\bs="(\d+)"', m[0])
        index = (int(style[1]) if style else 0) + len(xfs)
        return re.sub(r'\ss="\d+"', "", m[0]).replace(
            f'r="{m[1]}"', f'r="{m[1]}" s="{index}"', 1)  # fmt: skip

    return re.sub(r'<c\b[^>]*?\br="([A-Z]+\d+)"[^>]*>', box, sheet), styles


def _base(case: str) -> bytes:
    if case in SET:
        return (pivot_options.FILES / "r1.xlsx").read_bytes()
    kind, base = CASES[case]
    suite, name = base.split(":")
    data: bytes = importlib.import_module(f"capture.{suite}")._base(name)
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        parts = {info: z.read(info) for info in z.infolist()}
        names = {info.filename: info for info in parts}
    with xlio.open(io.BytesIO(data)) as book:
        table = next(t for t in book["Pivot"].pivot_tables)
        ref, sheet = table.location.ref, book["Pivot"].part
    text = parts[names[table.part]].decode("utf-8")
    if "style" not in kind:
        text = re.sub(r'(<pivotTableStyleInfo\b[^>]*?)\sname="[^"]*"', r"\1", text)
    if kind != "formats":
        text = re.sub(r"<formats\b.*?</formats>", "", text, flags=re.S)
    old = kind.startswith(("old", "auto"))
    if kind == "classic" or old:
        text = re.sub(r"<pivotTableDefinition\b", '<pivotTableDefinition gridDropZones="1"', text)
    if old:
        text = re.sub(rf'\s(?:{"|".join(_OLD)})="\d+"', "", text)
        text = re.sub(r'\s(?:showItems|showMultipleLabel|showMemberPropertyTips)="[^"]*"', "", text)
        text = text.replace("<pivotTableDefinition ", '<pivotTableDefinition showItems="0" '
                            'showMultipleLabel="0" showMemberPropertyTips="0" ', 1)  # fmt: skip
        cache = names[table.cache.part]
        xml = parts[cache].decode("utf-8")
        root = re.search(r"<pivotCacheDefinition\b[^>]*>", xml)
        assert root is not None
        head = re.sub(r'\s(?:createdVersion|refreshedVersion|minRefreshableVersion)="\d+"', "",
                      root[0])  # fmt: skip
        head = head.replace("<pivotCacheDefinition ", '<pivotCacheDefinition createdVersion="1" ')
        parts[cache] = xml.replace(root[0], head).encode("utf-8")
    if kind.startswith("auto"):
        text = re.sub(r'\s(?:autoFormatId|apply\w+Formats|useAutoFormatting)="[^"]*"', "", text)
        on = " ".join(f'apply{n}Formats="1"' for n in (
            "Number", "Border", "Font", "Pattern", "Alignment", "WidthHeight"))  # fmt: skip
        text = text.replace("<pivotTableDefinition ", "<pivotTableDefinition useAutoFormatting="
                            f'"1" autoFormatId="{kind.split()[1]}" {on} ', 1)  # fmt: skip
    parts[names[table.part]] = text.encode("utf-8")
    if old or kind.startswith("boxed"):
        styles = names["xl/styles.xml"]
        a, b = _boxed(parts[names[sheet]].decode("utf-8"), parts[styles].decode("utf-8"), ref)
        parts[names[sheet]], parts[styles] = a.encode("utf-8"), b.encode("utf-8")
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w") as z:
        for info, body in parts.items():
            z.writestr(info, body)
    return out.getvalue()


def borders(data: bytes) -> list[str]:
    """Each cell format's borders, as the capture writes them."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        styles = z.read("xl/styles.xml").decode("utf-8")
    block = re.search(r"<borders\b[^>]*>(.*?)</borders>", styles, re.S)
    found = re.findall(r"<border\b[^>]*/>|<border\b[^>]*>.*?</border>", block[1] if block else "",
                       re.S)  # fmt: skip
    drawn = []
    for xml in found:
        sides = re.findall(r'<(\w+) style="(\w+)"(?:/>|>(?:<color ([^/]*)/>)?</\1>)', xml)
        drawn.append("; ".join(f"{side} {line} {color}".strip().replace('"', "")
                               for side, line, color in sides))  # fmt: skip
    xfs = re.search(r"<cellXfs\b[^>]*>(.*?)</cellXfs>", styles, re.S)
    ids = re.findall(r'<xf\b[^>]*?\bborderId="(\d+)"', xfs[1] if xfs else "")
    return [drawn[int(i)] if int(i) < len(drawn) else "" for i in ids]


def records(data: bytes) -> list[list[str]]:
    """The pivot parts, and sheet ``Pivot``'s cells: value, number format, flags, borders."""
    out = [r for r in pivot_refresh.records(data) if r[0] != "cell"]
    edges = borders(data)
    with xlio.open(io.BytesIO(data)) as book:
        for cell in book["Pivot"].cells():
            xf = pivot_refresh._xf(data, cell.style)
            number = re.search(r'numFmtId="(\d+)"', xf)
            flags = " ".join(sorted(re.findall(r"\b(apply\w+|pivotButton)=", xf)))
            out.append(["cell", f"{cell.column},{cell.row}", repr(cell.value),
                        number[1] if number else "", flags, edges[cell.style]])  # fmt: skip
    return out


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in (*CASES, *SET):
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    refresh: list[dict[str, object]] = [{"op": "refresh_pivot", "pivot": "PT"}]
    return {**dict.fromkeys(CASES, refresh), **SET}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose pivot table has no style, refresh the pivot table, or "
        "set a table's style to none, and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_no_style.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_no_style.py from a table Excel built), refreshes the pivot table",
        "  (refresh_pivot) or sets its style to none (pivot_settings) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_no_style.py", method, job, result, _steps(),
                          records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_no_style.tsv``."""
    method = (
        "each case's base (written by capture/pivot_no_style.py from a table Excel for Windows "
        "built) opened, the pivot table refreshed through AppleScript (refresh table), and an "
        ".xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_no_style.py", list(CASES), _base,
                                      lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
