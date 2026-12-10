"""What Excel formats refreshing pivot tables with subtotals by function and formats of their own.

    uv run python -m capture.pivot_function_formats write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_function_formats read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_function_formats mac                      # <suite>.tsv

Each case's base is the table of ``tests/files/pivot_options/r1.xlsx`` (Region and Product on the
rows, Year on the columns, Sum of Amount) with one field's subtotals by function
(``capture/pivot_options.py``), in tabular form or with the subtotals below their groups where the
case says so, and four format records, each setting a property of its own (a fill, a bold font, a
number format, a border), so that each shows where they overlap. Each case is opened, its pivot
table refreshed (on Windows by the job's ``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case: the
pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them, each cell's
format resolved (``capture.pivot_formats``).
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import (
    apply_job,
    cli,
    pivot_formats,
    pivot_options,
    pivot_refresh,
    pivot_tabular,
    pivot_totals,
)
from capture.pivot_formats import _ALL, Area

SUITE = "pivot_function_formats"
_DXFS = ("red", "bold", "fmt:0.000", "box_thin")
_OFF = 'selected="0"'
_VAL0, _VAL = 'outline="0" fieldPosition="0"', 'fieldPosition="0"'
_LAB0 = 'dataOnly="0" labelOnly="1" outline="0" fieldPosition="0"'
_LAB = 'dataOnly="0" labelOnly="1" fieldPosition="0"'
_BOTH = 'dataOnly="0" outline="0" fieldPosition="0"'
_CLOSED = 'collapsedLevelsAreSubtotals="1" fieldPosition="0"'
_SUM, _COUNT, _DEFAULT = 'sumSubtotal="1"', 'countASubtotal="1"', 'defaultSubtotal="1"'


def _groups(f: int) -> dict[str, list[Area]]:
    """The areas by group, ``f`` the field whose subtotals are by function (1 Product)."""
    outer = [(0, [1], _OFF)] if f else []
    return {
        "item": [(_VAL0, [(f, [0], "")]), (_VAL, [(f, [1], "")]), (_CLOSED, [(f, [2], "")]),
                 (_LAB0, [(f, [1], "")])],
        "one": [(_VAL0, [(f, None, f"{_OFF} {_SUM}")]), (_LAB0, [(f, None, _SUM)]),
                (_VAL0, [(f, None, f"{_OFF} {_COUNT}")]), (_LAB0, [(f, None, _COUNT)])],
        "wide": [(_VAL0, [(f, [0], f"{_OFF} {_DEFAULT}")]), (_LAB0, [(f, [0], _DEFAULT)]),
                 (_VAL0, [(f, [1], f"{_OFF} {_ALL}")]), (_LAB0, [(f, [1], _ALL)])],
        "other": [(_VAL0, [(f, [0], f'{_OFF} avgSubtotal="1"')]),
                  (_LAB0, [(f, [0], 'avgSubtotal="1"')]), (_BOTH, [(f, [1], _SUM)]),
                  (_VAL0, [(1 - f, [0], "")])],
        "deep": [(_VAL0, [*outer, (f, [0], f"{_OFF} {_SUM}"), (2, [0], _OFF)]),
                 (_VAL, [(f, [1], f"{_SUM}")]), (_LAB, [(f, [1], _COUNT)]),
                 (_CLOSED, [(f, [0], f"{_OFF} {_SUM}")])],
    }  # fmt: skip


LAYOUTS = {  # the field, its functions, below its groups, tabular
    "sum_tab": (0, ["sum"], False, True),
    "two_tab": (0, ["sum", "count"], False, True),
    "two": (0, ["sum", "count"], False, False),
    "sum_top": (0, ["sum"], False, False),
    "sum_below": (0, ["sum"], True, False),
    "inner_tab": (1, ["sum", "count"], False, True),
    "inner": (1, ["sum", "count"], False, False),
}
CASES = {f"{layout}_{group}": (layout, group) for layout in LAYOUTS for group in _groups(0)}


def areas(case: str) -> list[Area]:
    layout, group = CASES[case]
    return _groups(LAYOUTS[layout][0])[group]


def _base(case: str) -> bytes:
    field, functions, below, tabular = LAYOUTS[CASES[case][0]]
    name = pivot_options.FIELDS[field]
    out = io.BytesIO()
    with zipfile.ZipFile(pivot_options.FILES / "r1.xlsx") as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                changes = [("subtotals", name, functions), *([("bottom", name)] if below else [])]
                xml = pivot_options.patch(body.decode("utf-8"), changes)
                records = "".join(f'<format dxfId="{k}">{pivot_formats.area(a)}</format>'
                                  for k, a in enumerate(areas(case)))  # fmt: skip
                xml = xml.replace("</dataFields>", f'</dataFields><formats count="{len(_DXFS)}">'
                                  f"{records}</formats>")  # fmt: skip
                body = xml.encode("utf-8")
            elif info.filename == "xl/styles.xml":
                dxfs = "".join(map(pivot_formats.dxf, _DXFS))
                given = f'<dxfs count="{len(_DXFS)}">{dxfs}</dxfs>'
                body = body.replace(b'<dxfs count="0"/>', given.encode())
            dst.writestr(info, body)
    data = out.getvalue()
    return pivot_tabular.tabular(data) if tabular else data


def records(data: bytes) -> list[list[str]]:
    parts = [r for r in pivot_refresh.records(data) if r[0] != "cell"]
    return parts + pivot_formats.bordered(data)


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
        f"{SUITE}: open a workbook whose pivot table has subtotals by function and "
        "formats of its own, "
        "refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_function_formats.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_function_formats.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_function_formats.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_function_formats.tsv``."""
    method = (
        "each case's base (written by capture/pivot_function_formats.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_function_formats.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
