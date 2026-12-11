"""What Excel does with the conditional formats of a pivot table's fields as the table changes.

    uv run python -m capture.pivot_conditions write_rules JOB_ID OUT_DIR     # tables and rules
    uv run python -m capture.pivot_conditions read_rules JOB_DIR RESULT_DIR  # <suite>_made.tsv
    uv run python -m capture.pivot_conditions write JOB_ID OUT_DIR           # their changes
    uv run python -m capture.pivot_conditions read JOB_DIR RESULT_DIR        # windows/<suite>.tsv
    uv run python -m capture.pivot_conditions mac                            # <suite>.tsv

The first job builds each table of ``LAYOUTS`` over the 24 records of
``capture/pivot_field_moves.py`` and gives it the layout's rules by a person's keys, each through
Home > Conditional Formatting > New Rule: cells selected, one of the dialog's three choices under
"Apply Rule To" (the selected cells; all cells showing a data field's values; those for two fields),
and a color scale, a data bar or a rule on the cell's value with a font of its own. The copies are
kept (stripped, as ``tests/files/pivot_conditions/<layout>.xlsx``). The second job opens one per
case and takes the case's steps: a refresh over the same source, a grown one and a shrunk one,
fields moved, taken off and put back, value fields added and removed, the layout changed, a field
grouped and ungrouped, the table moved. A copy is saved after each, and recorded as
``capture/pivot_field_moves.py`` records its own, with the ``Pivot`` sheet's conditional formats,
each differential format by what it says. On the Mac the cases that only refresh, through
AppleScript.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_refresh, pivot_totals
from capture import pivot_field_moves as moves
from capture.fixtures import strip
from capture.pivot_field_moves import RP, TWO, Step, _at, _keys, _settings, _table, _to, _value
from capture.pivot_grouped_slicers import _BY_HAND
from capture.pivot_load import anonymous
from capture.pivot_regroup import _UNGROUP

SUITE = "pivot_conditions"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
_WAIT = {"wait": 1}


def _swapped(old: dict[object, object]) -> list[list[object]]:
    return [[old.get(v, v) for v in row] for row in moves._rows()]


# the same size, its items others: some new among the old, and some gone
_GROWN = [[{"West": "South"}.get(v, v) if k in (3, 14) else {"pear": "fig"}.get(v, v) if k in (5, 9)
           else {"Web": "Phone"}.get(v, v) if k == 7 else v for v in row]
          for k, row in enumerate(moves._rows())]  # fmt: skip
_SHRUNK = _swapped({"East": "North", "cherry": "pear", "Web": "Store"})
_DATA = {"before": moves._rows(), "after": _GROWN, "again": _SHRUNK, "cells": {}}
_RANGE = pivot_refresh._ref(_DATA["before"])  # type: ignore[arg-type]


def _alt(letter: str) -> dict[str, object]:
    return {"chord": ["alt", letter]}


_OPEN = ({"key": "alt"}, _WAIT, "h", _WAIT, "l", _WAIT, "n", {"wait": 2})
_SCOPES = {"selection": (), "data": (_alt("w"), _WAIT), "field": (_alt("n"), _WAIT)}
_LOOKS: dict[str, tuple[object, ...]] = {
    "scale": (),  # the dialog's own first choice
    "bar": (_alt("o"), _WAIT, "d", _WAIT, {"key": "enter"}, _WAIT),
    # Format only cells that contain: Cell Value, greater than, 100, its font bold
    "than": (_alt("s"), _WAIT, {"key": "down"}, {"wait": 2}, _alt("o"), _WAIT, {"key": "tab"}, "g",
             _WAIT, {"key": "tab"}, "100", _alt("f"), {"wait": 2}, _alt("o"), _WAIT, "Bold",
             {"key": "enter"}, _WAIT, {"key": "tab"}),
}  # fmt: skip


def _rule(cells: str, scope: str, look: str) -> Step:
    return _keys(cells, *_OPEN, *_SCOPES[scope], *_LOOKS[look], {"picture": "rule"},
                 {"key": "enter"}, _WAIT)  # fmt: skip


Rules = list[tuple[str, str, str]]
# layout: what builds it, and its rules in the order given (each new one is Excel's first)
LAYOUTS: dict[str, tuple[list[Step], Rules]] = {
    "one": ([_table(RP, ["Channel"], [])], [
        ("B6", "field", "bar"), ("B5", "field", "than"), ("B6", "data", "scale"),
        ("B6:C8", "selection", "bar"), ("C12", "selection", "scale"),
        ("B9:D9", "selection", "than"), ("B17:C17", "selection", "scale"),
        ("D6:D8", "selection", "scale"), ("B6:B12", "selection", "scale"),
        ("A5:D7", "selection", "scale"), ("A6:A8", "selection", "than"),
        ("F5:F9", "selection", "scale"),
    ]),
    "two": ([_table(RP, ["Channel"], [], TWO)], [
        ("C7", "field", "bar"), ("B6", "field", "scale"), ("B7", "data", "than"),
        ("G7", "data", "scale"), ("B7:E9", "selection", "scale"), ("D8", "selection", "bar"),
        ("F18:G18", "selection", "scale"),
    ]),
    "values_rows": ([_table(RP, ["Channel"], [], TWO), _settings({"values_orientation": "rows"})], [
        ("B7", "field", "bar"), ("B8", "data", "scale"), ("B7:C8", "selection", "scale"),
        ("B41", "selection", "than"), ("B42:D42", "selection", "scale"),
    ]),
    "tabular": ([_table(RP, ["Channel"], []), _settings({"row_axis_layout": "tabular"})], [
        ("C5", "field", "bar"), ("C8", "field", "scale"), ("C5", "data", "than"),
        ("C5:D7", "selection", "scale"), ("C8:E8", "selection", "scale"),
        ("E6", "selection", "scale"),
    ]),
    "alone": ([_table(["Region"], [], [])], [
        ("B4", "data", "bar"), ("B4:B5", "selection", "than"), ("B4", "field", "scale"),
        ("B7", "selection", "scale"),
    ]),
    "columns": ([_table(["Region"], ["Channel", "Year"], [])], [
        ("B6", "field", "bar"), ("D6", "field", "scale"), ("B6", "data", "than"),
        ("B6:C7", "selection", "scale"), ("D7", "selection", "scale"),
        ("H6:H8", "selection", "scale"),
    ]),
    "deep": ([_table([*RP, "Channel"], [], [])], [
        ("B6", "field", "bar"), ("B5", "field", "scale"), ("B4", "field", "than"),
        ("B6", "selection", "scale"), ("B5:B7", "selection", "scale"), ("B4", "data", "scale"),
    ]),
    "page": ([_table(RP, [], ["Year"])], [
        ("B5", "field", "bar"), ("B5", "data", "scale"), ("B5:B7", "selection", "than"),
    ]),
}  # fmt: skip
_REFRESH: Step = {"op": "refresh_pivot", "pivot": "PT"}


def _source(sheet: str) -> list[Step]:
    """The source changed for another sheet's, and the table refreshed."""
    return [{"op": "copy_range", "range": f"{sheet}!{_RANGE}", "destination": "Data!A1"}, _REFRESH]


def _cut(cells: str, to: str) -> Step:
    return {"op": "cut_range", "range": f"Pivot!{cells}", "destination": to}


SAME, GROWN, SHRUNK = [_REFRESH], _source("Next"), _source("Next2")
_P, _R, _C, _Y = "Product", "Region", "Channel", "Year"
Steps = list[list[Step]]
_COMMON: dict[str, Steps] = {"same": [SAME], "grown": [GROWN], "shrunk": [SHRUNK]}
# layout: its cases' steps, a copy saved after each
CHANGES: dict[str, dict[str, Steps]] = {
    "one": {
        **_COMMON, "returned": [SHRUNK, GROWN],
        "p_col": [[_to(_P, "columns")], [_to(_P, "rows", 2)]], "p_first": [[_at(_P, 1)]],
        "p_filter": [[_to(_P, "filters")], [_to(_P, "rows", 2)]],
        "p_hid": [[_to(_P, "hidden")], SAME, [_to(_P, "rows", 2)]],
        "r_hid": [[_to(_R, "hidden")], [_to(_R, "rows", 1)]], "r_col": [[_to(_R, "columns")]],
        "c_row": [[_to(_C, "rows")]], "c_hid": [[_to(_C, "hidden")], [_to(_C, "columns")]],
        "c_filter": [[_to(_C, "filters")]], "y_row": [[_to(_Y, "rows")]],
        "y_col": [[_to(_Y, "columns")]],
        "add": [[_value("Units")], [_keys("B5", *moves._REMOVE)]],
        "tabular": [[_settings({"row_axis_layout": "tabular"})]],
        "no_grand": [[_settings({"row_grand": False, "column_grand": False})]],
        "no_subtotals": [[_settings({"field": _R, "subtotals": []})]],
        "descending": [[_settings({"field": _P, "auto_sort": {"order": "descending"}})]],
        "hide": [[_keys("A7", *moves._HIDE)]],
        "moved": [[_cut("A3:D17", "Pivot!H10")]], "moved_sheet": [[_cut("A3:D17", "Next!L3")]],
    },
    "two": {
        **_COMMON, "p_col": [[_to(_P, "columns")]], "p_hid": [[_to(_P, "hidden")]],
        "c_row": [[_to(_C, "rows")]], "c_hid": [[_to(_C, "hidden")]],
        "rows": [[_settings({"values_orientation": "rows"})]],
        "first": [[_settings({"values_position": 1})]],
        "amount": [[_keys("B6", *moves._REMOVE)], [_value("Amount")]],
        "units": [[_keys("C6", *moves._REMOVE)]],
    },
    "values_rows": {
        **_COMMON, "columns": [[_settings({"values_orientation": "columns"})]],
        "first": [[_settings({"values_position": 1})]], "p_hid": [[_to(_P, "hidden")]],
    },
    "tabular": {**_COMMON, "p_col": [[_to(_P, "columns")]], "c_row": [[_to(_C, "rows")]]},
    "alone": {
        **_COMMON, "group": [[_keys("A4:A5", *_BY_HAND)], [_keys("A4", *_UNGROUP)]],
        "c_col": [[_to(_C, "columns")]], "add": [[_value("Units")]],
        "r_col": [[_to(_R, "columns")]], "r_hid": [[_to(_R, "hidden")], [_to(_R, "rows")]],
    },
    "columns": {
        **_COMMON, "y_row": [[_to(_Y, "rows")]], "y_hid": [[_to(_Y, "hidden")]],
        "c_hid": [[_to(_C, "hidden")]], "y_first": [[_at(_Y, 1)]],
    },
    "deep": {
        **_COMMON, "p_hid": [[_to(_P, "hidden")]], "c_col": [[_to(_C, "columns")]],
        "c_first": [[_at(_C, 1)]],
    },
    "page": {
        **_COMMON, "y_col": [[_to(_Y, "columns")]],
        "chosen": [[_settings({"field": _Y, "current_page": "2024"})]],
        "y_hid": [[_to(_Y, "hidden")]],
    },
}  # fmt: skip
CASES: dict[str, tuple[str, Steps]] = {
    f"{layout}_{change}": (layout, steps)
    for layout, changes in CHANGES.items()
    for change, steps in changes.items()
}


def _copy(k: int, n: int) -> str:
    """The name of a case's copy after its step ``n``."""
    return f"case{k:03d}.{n}.xlsx"


def _steps() -> dict[str, list[Step]]:
    out: dict[str, list[Step]] = {}
    for k, (case, (_, steps)) in enumerate(CASES.items()):
        every: list[Step] = []
        for n, step in enumerate(steps, 1):
            every += [*step, {"op": "save_as", "name": _copy(k, n), "format": "xlsx"}]
        out[case] = every
    return out


def _rule_steps() -> dict[str, list[Step]]:
    return {layout: [*build, *(_rule(*r) for r in rules)]
            for layout, (build, rules) in LAYOUTS.items()}  # fmt: skip


_FORMATTING = re.compile(
    r"<((?:\w+:)?)conditionalFormatting\b[^>]*>.*?</\1conditionalFormatting>", re.S)  # fmt: skip


def records(data: bytes) -> list[list[str]]:
    """``capture.pivot_field_moves``' records, and the conditional formats of the sheets by name."""
    import xlio

    out = moves.records(data)
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        styles = z.read("xl/styles.xml").decode()
        dxfs = moves._list(styles, "dxfs", "dxf")

        def said(m: re.Match[str]) -> str:
            return f'dxf="{re.sub(r"[<>]", "", dxfs[int(m[1])]).replace(chr(34), "")}"'

        with xlio.open(io.BytesIO(data)) as book:
            parts = {sheet.name: sheet.part for sheet in book}
        for name, part in parts.items():
            text = z.read(part).decode()
            for k, m in enumerate(_FORMATTING.finditer(text)):
                row = re.sub(r'\bdxfId="(\d+)"', said, m[0])
                out.append(["format", f"{name}!{k}", pivot_refresh._one_line(row)])
    return out


def rule_bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for layout in LAYOUTS:
        out[layout] = folder / f"{SUITE}_{layout}.xlsx"
        pivot_refresh._book(out[layout], _DATA)
    return out


def write_rules(job_id: str, out: Path) -> Path:
    """The folder of the Windows job that makes the tables and their rules."""
    purpose = (
        f"{SUITE}_made: open a workbook, build a pivot table and give it conditional formats by "
        "the New Formatting Rule dialog's keys, each of the choices of Apply Rule To, and save it"
    )
    return apply_job.write(job_id, out, purpose, _rule_steps(), rule_bases(out / f"{job_id}.b"))


def read_rules(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_conditions_made.tsv``, its job, and the kept tables."""
    FILES.mkdir(parents=True, exist_ok=True)
    for k, layout in enumerate(LAYOUTS):
        path = result / "artifacts" / f"case{k:02d}.saved.xlsx"
        if path.exists():
            (FILES / f"{layout}.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of the source workbook (built by",
        "  capture/pivot_conditions.py), builds the layout's pivot table and gives it its rules by",
        "  keys in the New Formatting Rule dialog (press_keys), and saves an .xlsx copy (kept",
        "  stripped as tests/files/pivot_conditions/<layout>.xlsx)",
    ]
    return apply_job.read(f"{SUITE}_made", "capture/pivot_conditions.py", method, job, result,
                          _rule_steps(), records)  # fmt: skip


def bases(_: Path) -> dict[str, Path]:
    return {case: FILES / f"{layout}.xlsx" for case, (layout, _) in CASES.items()}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a pivot table with conditional formats on its fields, refresh it over a "
        "source that changed or change its fields, values, layout, groups or place, saving a copy "
        "after each"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_conditions.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of the case's table (tests/files/",
        "  pivot_conditions/<layout>.xlsx, its rules made in Excel's dialog), takes the case's",
        "  steps and saves an .xlsx copy after each, recorded with the step's number before the",
        "  kind",
    ]
    numbers = {case: k for k, case in enumerate(CASES)}

    def every(case: str, _: bytes) -> list[list[str]]:
        out = []
        for n in range(1, len(CASES[case][1]) + 1):
            copy = (result / "artifacts" / _copy(numbers[case], n)).read_bytes()
            out += [[f"{n}:{row[0]}", *row[1:]] for row in records(copy)]
        return out

    return apply_job.read(SUITE, "capture/pivot_conditions.py", method, job, result, _steps(),
                          records, case_records=every)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_conditions.tsv``, the refreshes."""
    refs = {"same": None, "grown": _RANGE}
    cases = [c for c in CASES if c.rsplit("_", 1)[1] in refs]
    method = (
        "each layout's table kept from the Windows job (tests/files/pivot_conditions/) opened, the "
        "grown source copied over the pivot's in the cases named so, the pivot table refreshed "
        "through AppleScript (copy range, refresh table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(
        SUITE, "capture/pivot_conditions.py", cases,
        lambda case: (FILES / f"{CASES[case][0]}.xlsx").read_bytes(),
        lambda case: refs[case.rsplit("_", 1)[1]], method, records, '"PT"',
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write_rules": (write_rules, ["job_id", "out:path"], "write the folder of the job that "
                        "makes the tables and their rules"),
        "read_rules": (read_rules, ["job:path", "result:path"], "read that job's result"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the refreshes in Excel for Mac"),
    })  # fmt: skip
