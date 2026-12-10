"""What Excel writes as the fields of a pivot table that exists move, leave and come back.

    uv run python -m capture.pivot_field_moves write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_field_moves read JOB_DIR RESULT_DIR  # windows/<suite>.tsv

Each case builds one of the tables of ``LAYOUTS`` over 24 records (``_rows``) and dresses it: its
cells given fills, number formats, borders or fonts (``_painted``, which Excel keeps as format
records of the table's), items hidden, renamed and sorted, filters, a slicer, a cell filled beside
it. A copy is kept (stripped, as ``tests/files/pivot_field_moves/<layout>.xlsx``: one per layout,
alike in its cases). Then the case's steps: fields moved between the rows, the columns and the
report filters, reordered, taken off and put back, value fields added and removed, through the
object model (``pivot_settings``) or by keys, some with a refresh between. A copy is saved after
each, and recorded, its rows' kind after the step's number (``1:cell``): the pivot and slicer parts
and the ``Pivot`` sheet's cells, as ``capture/pivot_slicers.py`` records them, with the differential
formats and the cells' fills, fonts and borders by what they say.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_refresh, pivot_slicers
from capture.fixtures import strip
from capture.pivot_load import anonymous

SUITE = "pivot_field_moves"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
HEADER = ["Region", "Product", "Channel", "Year", "Size", "Amount", "Units"]
Step = dict[str, object]


def _rows() -> list[list[object]]:
    """24 records whose values are first seen out of order, some combinations missing."""
    out: list[list[object]] = [list(HEADER)]
    k = 0
    for region in ("West", "East", "North"):
        for product in ("pear", "Apple", "cherry"):
            for channel in ("Web", "Store"):
                for year in (2025, 2024):
                    k += 1
                    if k % 3 == 2:
                        continue
                    out.append([region, product, channel, year, (30, 5, 12)[k % 4 % 3],
                                10 * k + k * k % 7, k * 11 % 17 + 1])  # fmt: skip
    return out


_DATA = {"before": _rows(), "after": _rows(), "cells": {}}
_RANGE = pivot_refresh._ref(_DATA["before"])  # type: ignore[arg-type]


def _settings(*settings: dict[str, object]) -> Step:
    return {"op": "pivot_settings", "pivot": "PT", "settings": list(settings)}


def _to(field: str, axis: str, position: int | None = None) -> Step:
    place = {} if position is None else {"position": position}
    return _settings({"field": field, "orientation": axis, **place})


def _at(field: str, position: int) -> Step:
    return _settings({"field": field, "position": position})


def _value(field: str) -> Step:
    return _settings({"add_data_field": field, "function": "sum"})


def _text(cell: str, text: str) -> Step:
    return {"op": "set_text", "range": f"Pivot!{cell}", "text": [[text]]}


def _keys(cell: str, *keys: object) -> Step:
    return {"op": "press_keys", "sheet": "Pivot", "select": cell, "keys": list(keys)}


_WAIT = {"wait": 1}
_REMOVE = ({"key": "shift_f10"}, _WAIT, "v", _WAIT)  # the menu's Remove "field"
_HIDE = ({"key": "shift_f10"}, _WAIT, "t", _WAIT, "h", _WAIT)  # Filter > Hide Selected Items
_REFRESH: Step = {"op": "refresh_pivot", "pivot": "PT"}
_TABULAR = _settings({"row_axis_layout": "tabular"})
_OUTLINE = _settings({"row_axis_layout": "outline"})


def _cells(columns: str, rows: list[int]) -> list[str]:
    return [f"{c}{r}" for r in rows for c in columns]


def _painted(cells: list[str]) -> list[Step]:
    """Each cell's format, in turn a fill, a number format, a border and a font."""
    out: list[Step] = []
    for k, cell in enumerate(cells):
        looks: tuple[dict[str, object], ...] = (
            {"interior": {"color": 0x200000 + 0x0105 * (k + 1)}},
            {"number_format": f"0.0\\{chr(97 + k % 26)}"},
            {"borders": {"bottom": {"line_style": 1, "weight": 2, "color": 0x0105 * (k + 1)}}},
            {"font": {"bold": True, "color": 0x400000 + 0x0105 * (k + 1)}},
        )
        out.append({"op": "format", "range": f"Pivot!{cell}", **looks[k % 4]})
    return out


def _table(
    rows: list[str], columns: list[str], filters: list[str], values: tuple[str, ...] = ("Amount",)
) -> Step:
    axes = {"rows": rows, "columns": columns, "filters": filters}
    return {
        "op": "pivot_table", "source": f"Data!{_RANGE}", "destination": "Pivot!A3", "name": "PT",
        **{k: v for k, v in axes.items() if v},
        "values": [{"field": v, "function": "sum"} for v in values],
    }  # fmt: skip


RP = ["Region", "Product"]
TWO = ("Amount", "Units")
# layout: what builds and dresses it
LAYOUTS: dict[str, list[Step]] = {
    "one": [_table(RP, ["Channel"], ["Year"]),
            *_painted(["A1", "B1", "A3", "B3", *_cells("ABCD", [4, 5, 6, 7, 8, 9, 17])])],
    "tabular": [_table(RP, ["Channel"], ["Year"]), _TABULAR,
                *_painted(["A3", "C3", *_cells("ABCDE", [4, 5, 6, 7, 8, 9, 17])])],
    "outline": [_table(RP, ["Channel"], []), _OUTLINE,
                *_painted(["A3", "C3", *_cells("ABCDE", [4, 5, 6, 7, 8, 9, 17])])],
    "two": [_table(RP, ["Channel"], ["Year"], TWO),
            *_painted(["B3", "B4", "D4", "F4", "G4", *_cells("ABCDFG", [5, 6, 7, 8, 18])])],
    "values_rows": [_table(RP, ["Channel"], ["Year"], TWO),
                    _settings({"values_orientation": "rows"}),
                    *_painted(_cells("ABCD", [4, 5, 6, 7, 8, 9, 10, 41, 42]))],
    "deep": [_table([*RP, "Channel"], ["Year"], []), _TABULAR,
             *_painted(_cells("ABCDEF", [3, 4, 5, 6, 8, 12, 26]))],
    # grand total records named after fields that then go to the report filters
    "grand": [_table(RP, ["Channel"], [], TWO),
              *_painted([*_cells("FG", [5, 6, 7, 8, 9, 10, 18]), *_cells("BCDE", [18, 6])])],
    "grand_rows": [_table(["Region"], ["Channel", "Product"], [], TWO),
                   _settings({"values_orientation": "rows"}),
                   *_painted([*_cells("BCDEFGH", [15, 16]), *_cells("AI", [4, 5, 6, 7, 15])])],
    "grand_one": [_table(RP, ["Channel"], []), *_painted(_cells("ABCD", [4, 5, 6, 7, 8, 17]))],
    # fields dressed: items, settings, filters; no formats
    "items": [_table(RP, ["Channel"], ["Year"]), _text("A6", "Pears"), _text("A5", "Eastern"),
              _keys("A7", *_HIDE)],
    "settings": [
        _table(RP, ["Channel"], []),
        _settings(
            {"field": "Product", "subtotals": ["sum", "average"], "caption": "Prod",
             "auto_sort": {"order": "descending", "by": "Sum of Amount"}},
            {"field": "Region", "caption": "Area", "subtotals": ["max"],
             "auto_sort": {"order": "descending"}},
        ),
    ],
    "filters": [
        _table(RP, ["Channel"], []),
        {"op": "pivot_filter", "pivot": "PT", "field": "Product", "type": "caption_does_not_equal",
         "value1": "pear"},
        {"op": "pivot_filter", "pivot": "PT", "field": "Region", "type": "top_count", "value1": 2,
         "data_field": "Sum of Amount"},
    ],
    "page": [_table(RP, [], ["Year", "Channel"]),
             _settings({"field": "Year", "current_page": "2024"})],
    "slicer": [_table(RP, [], []),
               {"op": "slicer", "pivot": "PT", "field": "Product", "sheet": "Pivot"},
               {"op": "slicer_select", "cache": "Slicer_Product", "selected": ["Apple", "pear"]}],
    "values": [_table(RP, [], [], TWO),
               _settings({"field": "Product",
                          "auto_sort": {"order": "descending", "by": "Sum of Units"}}),
               {"op": "pivot_filter", "pivot": "PT", "field": "Region", "type": "top_count",
                "value1": 2, "data_field": "Sum of Units"}],
    # cells in the way: beside the table, and above it
    "beside": [_table(RP, ["Channel"], []), _text("F5", "in the way"), _text("A30", "below")],
    "above": [_table(RP, [], []), _text("A1", "above")],
    "high": [{**_table(RP, [], []), "destination": "Pivot!A1"}],
}  # fmt: skip
P_COL, P_HID = _to("Product", "columns"), _to("Product", "hidden")
P_BACK, P_FILTER = _to("Product", "rows", 2), _to("Product", "filters")
R_COL = _to("Region", "columns")
R_HID, R_BACK = _to("Region", "hidden"), _to("Region", "rows", 1)
C_ROW, C_HID = _to("Channel", "rows"), _to("Channel", "hidden")
C_FILTER, C_BACK = _to("Channel", "filters"), _to("Channel", "columns")
# layout: its cases' steps, a copy saved after each
MOVES: dict[str, dict[str, list[Step]]] = {
    "one": {
        "p_col": [P_COL, P_BACK], "p_first": [_at("Product", 1)], "p_filter": [P_FILTER, P_BACK],
        "p_hid": [P_HID, P_BACK], "r_hid": [R_HID, _REFRESH, R_BACK],
        "r_col": [R_COL], "c_row": [C_ROW], "c_first": [_to("Channel", "rows", 1)],
        "c_hid": [C_HID, C_BACK],
        "y_row": [_to("Year", "rows")], "size": [_to("Size", "rows", 1), _to("Size", "filters")],
        "add": [_value("Units"), _keys("B5", *_REMOVE)],
    },
    "tabular": {"p_col": [P_COL, P_BACK], "p_first": [_at("Product", 1)], "p_filter": [P_FILTER],
                "r_col": [R_COL], "c_row": [C_ROW]},
    "outline": {"p_col": [P_COL], "p_first": [_at("Product", 1)], "c_row": [C_ROW],
                "c_hid": [C_HID], "r_hid": [R_HID]},
    "two": {"p_col": [P_COL], "p_first": [_at("Product", 1)], "c_row": [C_ROW],
            "c_hid": [C_HID, C_BACK], "rows": [_settings({"values_orientation": "rows"})],
            "first": [_settings({"values_position": 1})]},
    "values_rows": {"first": [_settings({"values_position": 1})], "c_row": [C_ROW],
                    "p_hid": [P_HID], "p_col": [P_COL],
                    "columns": [_settings({"values_orientation": "columns"})]},
    "deep": {"crp": [_at("Channel", 1)], "pcr": [_at("Region", 3)], "p_hid": [P_HID],
             "p_col": [P_COL], "size": [_to("Size", "rows", 2)]},
    "grand": {
        "p_c": [P_FILTER, C_HID], "p_c_filter": [P_FILTER, C_FILTER],
        "r_c": [_to("Region", "filters"), C_HID], "both": [P_FILTER, _to("Year", "filters"), C_HID],
        "c_p": [C_HID, P_FILTER], "back": [P_FILTER, C_HID, C_BACK, P_BACK],
        "c_row": [P_FILTER, C_ROW], "p_col": [P_FILTER, _to("Product", "columns"), C_HID],
    },
    "grand_rows": {
        "p_r": [P_FILTER, R_HID], "c_r": [C_FILTER, R_HID], "pc_r": [P_FILTER, C_FILTER, R_HID],
        "p_r_filter": [P_FILTER, _to("Region", "filters")], "r_p": [R_HID, P_FILTER],
        "r_col": [P_FILTER, _to("Region", "columns")],
    },
    "grand_one": {
        "p_c_add": [P_FILTER, C_HID, _value("Units")],
        "p_add_c": [P_FILTER, _value("Units"), C_HID],
        "r_c_add": [_to("Region", "filters"), C_HID, _value("Units")],
    },
    "items": {"p_col": [P_COL, P_BACK], "p_filter": [P_FILTER, P_HID, P_BACK],
              "p_hid": [P_HID, P_BACK], "p_refresh": [P_HID, _REFRESH, P_BACK],
              "r_filter": [_to("Region", "filters")]},
    "settings": {"p_col": [P_COL], "p_filter": [P_FILTER, P_BACK],
                 "p_refresh": [P_HID, _REFRESH, P_BACK], "r_col": [R_COL]},
    "filters": {"p_col": [P_COL], "p_filter": [P_FILTER, P_BACK],
                "r_hid": [R_HID, _REFRESH, R_BACK], "r_col": [R_COL]},
    "page": {"y_row": [_to("Year", "rows")],
             "y_hid": [_to("Year", "hidden"), _to("Year", "filters")],
             "y_last": [_at("Year", 1)]},
    "slicer": {"p_hid": [P_HID, _REFRESH, P_BACK], "p_filter": [P_FILTER], "p_col": [P_COL]},
    "values": {"units": [_keys("C5", *_REMOVE), _value("Units")],
               "amount": [_keys("B5", *_REMOVE), _value("Amount")]},
    "beside": {"p_col": [P_COL, {"op": "clear", "range": "Pivot!F5", "what": "all"}, _REFRESH]},
    "above": {"filter": [_to("Year", "filters"), _REFRESH]},
    "high": {"filter": [P_FILTER, C_FILTER, P_HID, C_HID]},
}  # fmt: skip
CASES = {f"{layout}_{move}": (layout, steps)
         for layout, moves in MOVES.items() for move, steps in moves.items()}  # fmt: skip


def _copy(k: int, n: int) -> str:
    """The name of a case's copy after its step ``n``, 0 for the table as built."""
    return f"case{k:03d}.{n}.xlsx"


def _steps() -> dict[str, list[Step]]:
    out: dict[str, list[Step]] = {}
    for k, (case, (layout, steps)) in enumerate(CASES.items()):
        every: list[Step] = [*LAYOUTS[layout],
                             {"op": "save_as", "name": _copy(k, 0), "format": "xlsx"}]  # fmt: skip
        for n, step in enumerate(steps, 1):
            every += [step, {"op": "save_as", "name": _copy(k, n), "format": "xlsx"}]
        out[case] = every
    return out


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        pivot_refresh._book(out[case], _DATA)
    return out


def _list(styles: str, name: str, one: str) -> list[str]:
    held = re.search(rf"<{name}\b[^>]*>(.*?)</{name}>", styles, re.S)
    return re.findall(rf"<{one}\b[^>]*/>|<{one}\b.*?</{one}>", held[1], re.S) if held else []


def records(data: bytes) -> list[list[str]]:
    """``capture.pivot_slicers``' records, each differential format and cell format said out."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        styles = z.read("xl/styles.xml").decode()
    lists = {"fontId": _list(styles, "fonts", "font"), "fillId": _list(styles, "fills", "fill"),
             "borderId": _list(styles, "borders", "border")}  # fmt: skip
    dxfs = _list(styles, "dxfs", "dxf")

    def said(m: re.Match[str]) -> str:
        if m[2] == "0":
            return ""
        return f'{m[1]}="{re.sub("[<>]", "", lists[m[1]][int(m[2])]).replace(chr(34), "")}"'

    out = []
    for row in pivot_slicers.records(data):
        if row[0] == "cell":
            row = [*row[:2], re.sub(r'(fontId|fillId|borderId)="(\d+)"', said, row[2])]
        elif "pivotTables/" in row[1]:
            row = [*row[:2], re.sub(r'dxfId="(\d+)"', lambda m: 'dxf="' + re.sub(
                r'[<>"]', "", dxfs[int(m[1])]) + '"', row[2])]  # fmt: skip
        out.append(row)
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, build and format a pivot table and save a copy, then move its "
        "fields between its areas, take them off and put them back, saving a copy after each"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_field_moves.tsv``, its job, and the kept builds."""
    FILES.mkdir(parents=True, exist_ok=True)
    numbers = {case: k for k, case in enumerate(CASES)}
    for case, (layout, _) in CASES.items():
        path = result / "artifacts" / _copy(numbers[case], 0)
        if path.exists() and not (FILES / f"{layout}.xlsx").exists():
            (FILES / f"{layout}.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of the source workbook (built by",
        "  capture/pivot_field_moves.py), builds and dresses the case's pivot table, saves a copy",
        "  (kept stripped as tests/files/pivot_field_moves/<layout>.xlsx), and after each of the",
        "  case's steps another, recorded with the step's number before the kind",
    ]

    def every(case: str, _: bytes) -> list[list[str]]:
        out = []
        for n in range(1, len(CASES[case][1]) + 1):
            copy = (result / "artifacts" / _copy(numbers[case], n)).read_bytes()
            out += [[f"{n}:{row[0]}", *row[1:]] for row in records(copy)]
        return out

    return apply_job.read(SUITE, "capture/pivot_field_moves.py", method, job, result, _steps(),
                          records, case_records=every)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
