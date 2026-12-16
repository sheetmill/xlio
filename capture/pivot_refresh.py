"""What Excel writes when it refreshes a pivot table after its source range changes.

    uv run python -m capture.pivot_refresh write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_refresh read JOB_DIR RESULT_DIR  # windows/pivot_refresh.tsv
    uv run python -m capture.pivot_refresh mac                      # pivot_refresh.tsv

Each case's base (XlsxWriter's) holds the source on sheet ``Data``, the same range as it is
after the change on sheet ``Next`` (and, for ``return``, a second change on ``Next2``), and
cells of its own on sheet ``Pivot``. On Windows the job's ``pivot_table`` builds the pivot table
``PT`` at ``Pivot!A3`` from ``Data`` (rows, columns and data fields of :data:`CASES`; the core
subset: compact layout, sum and count) and saves the workbook (``case<k>.before.xlsx``, kept
stripped as ``tests/files/pivot_refresh/<case>.before.xlsx``, and for ``return`` the workbook
between its two refreshes as ``<case>.middle.xlsx``); then ``copy_range`` copies
``Next`` over ``Data``, ``refresh_pivot`` refreshes ``PT`` (``PivotTable.RefreshTable``) and an
``.xlsx`` copy is saved (kept as ``<case>.after.xlsx``), operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md.
On the Mac each kept ``before`` copy is opened, ``Next`` copied over ``Data`` and the table
refreshed through AppleScript (``copy range``, ``refresh table``), and a copy saved. Recorded per
case: the pivot cache definition (``refreshedDate`` and ``refreshedBy`` blanked), its records,
the pivot table part, and each cell of sheet ``Pivot`` with its cell format and number format.
"""

from __future__ import annotations

import datetime
import functools
import io
import re
import zipfile
from pathlib import Path
from typing import Any

from capture import apply_job, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.fixtures import strip
from capture.paths import write_capture
from capture.pivot_load import anonymous
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _osascript, _quoted

SUITE = "pivot_refresh"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / "pivot_refresh"
D = datetime.datetime


class Err(str):
    """An error cell, written as a formula giving it."""


FORMULAS = {"#N/A": "=NA()", "#DIV/0!": "=1/0", "#VALUE!": '="a"+1', "#NUM!": "=SQRT(-1)",
            "#REF!": "=#REF!", "#NULL!": "=A1 A2"}  # fmt: skip
H = ["Region", "Product", "Amount", "Units"]
BASIC = [H, ["East", "Apple", 10, 1], ["East", "Banana", 20, 2], ["West", "Apple", 30, 3],
         ["West", "Cherry", 40, 4], ["North", "Banana", 50, 5], ["North", "Cherry", 60, 6],
         ["East", "Cherry", 70, 7], ["West", "Banana", 80, 8]]  # fmt: skip
BASIC_AFTER = [r[:] for r in BASIC]
BASIC_AFTER[1][2] = 11
BASIC_AFTER[4][1] = "Avocado"
BASIC_AFTER[5][0] = BASIC_AFTER[6][0] = "South"
RETURN = [r[:] for r in BASIC_AFTER]
RETURN[5][0] = RETURN[6][0] = "North"
RETURN[4][1] = "Zucchini"
TWO_AFTER = [r[:] for r in BASIC]
TWO_AFTER[8][0] = None
TWO_AFTER[3][2] = "n/a"
KEYS = ["banana", "Apple", "apple", "cherry", "10", 10, 9, 0.5, 100, D(2024, 3, 1), True, False,
        Err("#N/A"), Err("#VALUE!"), None, "Zed", "1a"]  # fmt: skip
KEYS_AFTER = ["banana", "Apple", "APPLE", "aardvark", "10", 10, 9, 0.5, 5, D(2024, 3, 1), True,
              False, Err("#N/A"), Err("#NUM!"), None, "Zed", D(2025, 1, 1)]  # fmt: skip
AGG = [["Grp", "V"], ["num", 1], ["num", 2], ["txt", 1], ["txt", "x"], ["blank", 1],
       ["blank", None], ["err", 1], ["err", Err("#N/A")], ["err2", Err("#DIV/0!")],
       ["err2", Err("#N/A")], ["alltxt", "x"], ["alltxt", "y"], ["neg", -1.5],
       ["neg", 0.25]]  # fmt: skip
AGG_AFTER = [r[:] for r in AGG]
AGG_AFTER[8][1] = 7
AGG_AFTER[1][1] = "q"
SHRINK = [H] + [[r, p, 1, 1] for r in ["R1", "R2", "R3", "R4", "R5"] for p in ["P1", "P2", "P3"]]
SHRINK_AFTER = [H] + [[["R1", "R2"][i % 2], ["P1", "P2"][(i // 2) % 2], 1, 1] for i in range(15)]
FMT = [["Dt", "Amount"], [D(2024, 1, 5), 1234.5], [D(2024, 1, 5), 0.25], [D(2023, 7, 9), 10],
       [D(2024, 2, 29), -3]]  # fmt: skip
FMT_AFTER = [r[:] for r in FMT]
FMT_AFTER[2][0] = D(2022, 1, 1)
NEST = [H, ["East", "Apple", 10, 1], ["East", "Banana", 20, 2], ["West", "Apple", 30, 3],
        ["West", "Cherry", 40, 4], ["North", "Banana", 50, 5], ["East", "Apple", 5, 6]]  # fmt: skip
NEST_AFTER = [r[:] for r in NEST]
NEST_AFTER[6][1] = "Apricot"
NESTCOL_AFTER = [r[:] for r in NEST]
NESTCOL_AFTER[2][3] = 9
NESTCOL_AFTER[4][1] = "Kiwi"

# case -> before, after, rows, columns, values, cells on Pivot, number formats on Data and Next,
# a second change (or None)
CASES: dict[str, dict[str, Any]] = {
    "basic": {
        "before": BASIC,
        "after": BASIC_AFTER,
        "rows": ["Region"],
        "cols": ["Product"],
        "values": [("Amount", "sum")],
        "cells": {"H20": "stay"},
    },
    "unchanged": {
        "before": BASIC,
        "after": BASIC,
        "rows": ["Region"],
        "cols": ["Product"],
        "values": [("Amount", "sum")],
        "cells": {},
    },
    "two": {
        "before": BASIC,
        "after": TWO_AFTER,
        "rows": ["Region"],
        "cols": [],
        "values": [("Amount", "sum"), ("Product", "count")],
        "cells": {},
    },
    "order": {
        "before": [["Key", "One"]] + [[k, 1] for k in KEYS],
        "after": [["Key", "One"]] + [[k, 1] for k in KEYS_AFTER],
        "rows": ["Key"],
        "cols": [],
        "values": [("One", "sum")],
        "cells": {},
    },
    "agg": {
        "before": AGG,
        "after": AGG_AFTER,
        "rows": ["Grp"],
        "cols": [],
        "values": [("V", "sum"), ("V", "count")],
        "cells": {},
    },
    "shrink": {
        "before": SHRINK,
        "after": SHRINK_AFTER,
        "rows": ["Region"],
        "cols": ["Product"],
        "values": [("Amount", "sum")],
        "cells": {"H3": "right", "A20": "below"},
    },
    "grow": {
        "before": SHRINK_AFTER,
        "after": SHRINK,
        "rows": ["Region"],
        "cols": ["Product"],
        "values": [("Amount", "sum")],
        "cells": {"F4": "occupied", "A20": "below"},
    },
    "fmt": {
        "before": FMT,
        "after": FMT_AFTER,
        "rows": ["Dt"],
        "cols": [],
        "values": [("Amount", "sum")],
        "cells": {},
        "formats": {"A": "yyyy-mm-dd", "B": "#,##0.00"},
    },
    "nest": {
        "before": NEST,
        "after": NEST_AFTER,
        "rows": ["Region", "Product"],
        "cols": [],
        "values": [("Amount", "sum")],
        "cells": {},
    },
    "nestcol": {
        "before": NEST,
        "after": NESTCOL_AFTER,
        "rows": ["Region"],
        "cols": ["Product", "Units"],
        "values": [("Amount", "sum")],
        "cells": {},
    },
    "return": {
        "before": BASIC,
        "after": BASIC_AFTER,
        "rows": ["Region"],
        "cols": ["Product"],
        "values": [("Amount", "sum")],
        "cells": {},
        "again": RETURN,
    },
}


def _ref(rows: list[list[Any]]) -> str:
    return f"A1:{chr(64 + len(rows[0]))}{len(rows)}"


def _write(wb: Any, ws: Any, rows: list[list[Any]], formats: dict[str, str]) -> None:
    fmts = {col: wb.add_format({"num_format": code}) for col, code in formats.items()}
    date = wb.add_format({"num_format": "yyyy-mm-dd"})
    for r, row in enumerate(rows):
        for c, value in enumerate(row):
            fmt = fmts.get(chr(65 + c)) if r else None
            if value is None:
                if fmt is not None:
                    ws.write_blank(r, c, None, fmt)
            elif isinstance(value, Err):
                ws.write_formula(r, c, FORMULAS[value], fmt, str(value))
            elif isinstance(value, datetime.datetime):
                ws.write_datetime(r, c, value, fmt or date)
            elif isinstance(value, bool):
                ws.write_boolean(r, c, value, fmt)
            elif isinstance(value, str):
                ws.write_string(r, c, value, fmt)
            else:
                ws.write_number(r, c, value, fmt)


def _book(path: Path, case: dict[str, Any]) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    formats = case.get("formats", {})
    _write(wb, wb.add_worksheet("Data"), case["before"], formats)
    _write(wb, wb.add_worksheet("Next"), case["after"], formats)
    if case.get("again"):
        _write(wb, wb.add_worksheet("Next2"), case["again"], formats)
    pivot = wb.add_worksheet("Pivot")
    for ref, text in case["cells"].items():
        pivot.write_string(ref, text)
    wb.close()


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for name, case in CASES.items():
        out[name] = folder / f"pivot_refresh_{name}.xlsx"
        _book(out[name], case)
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    out: dict[str, list[dict[str, object]]] = {}
    for k, (name, case) in enumerate(CASES.items()):
        ref = _ref(case["before"])
        build = {"op": "pivot_table", "source": f"Data!{ref}", "destination": "Pivot!A3",
                 "name": "PT", "rows": case["rows"],
                 "values": [{"field": f, "function": fn} for f, fn in case["values"]]}  # fmt: skip
        if case["cols"]:
            build["columns"] = case["cols"]
        steps: list[dict[str, object]] = [
            build,
            {"op": "save_as", "name": f"case{k:02d}.before.xlsx", "format": "xlsx"},
            {"op": "copy_range", "range": f"Next!{ref}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
        if case.get("again"):
            steps += [
                {"op": "save_as", "name": f"case{k:02d}.middle.xlsx", "format": "xlsx"},
                {"op": "copy_range", "range": f"Next2!{ref}", "destination": "Data!A1"},
                {"op": "refresh_pivot", "pivot": "PT"},
            ]
        out[name] = steps
    return out


def records(data: bytes) -> list[list[str]]:
    """The cache definition, its records, the pivot table part and sheet ``Pivot``'s cells."""
    import xlio

    out = []
    with zipfile.ZipFile(io.BytesIO(anonymous(data))) as z:
        for name in sorted(z.namelist()):
            if name.startswith(("xl/pivotCache/", "xl/pivotTables/pivotTable")) and not (
                name.endswith(".rels")
            ):
                text = z.read(name).decode()
                text = re.sub(r'\brefreshedDate="[^"]*"', 'refreshedDate="*"', text)
                out.append(["part", re.sub(r"\d+\.xml$", ".xml", name), _one_line(text)])
    with xlio.open(io.BytesIO(data)) as book:
        styles = book.styles
        for cell in book["Pivot"].cells():
            xf = styles.cell_formats[cell.style] if cell.style < len(styles.cell_formats) else None
            form = "" if xf is None else f"{xf.number_format_id}:{xf.number_format or ''}"
            xml = _xf(data, cell.style)
            out.append(["cell", f"{cell.column},{cell.row}",
                        f"{cell.value!r}\t{cell.type}\t{form}\t{xml}"])  # fmt: skip
    return out


def _xf(data: bytes, index: int) -> str:
    xfs = _xfs(data)
    if xfs is None:
        return ""
    return xfs[index] if index < len(xfs) else ""


@functools.lru_cache(maxsize=4)
def _xfs(data: bytes) -> tuple[str, ...] | None:
    """The ``<xf>`` elements of a workbook's ``cellXfs``, as written: read once per workbook."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        styles = z.read("xl/styles.xml").decode()
    block = re.search(r"<cellXfs\b[^>]*>(.*?)</cellXfs>", styles, re.S)
    if block is None:
        return None
    return tuple(re.findall(r"<xf\b[^>]*/>|<xf\b[^>]*>.*?</xf>", block[1], re.S))


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, build a pivot table and save a copy, copy a changed source "
        "over the pivot's source, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_refresh.tsv``, its job, and the kept workbooks."""
    FILES.mkdir(parents=True, exist_ok=True)
    for k, name in enumerate(CASES):
        for stage, saved in (("before", f"case{k:02d}.before.xlsx"),
                             ("middle", f"case{k:02d}.middle.xlsx"),
                             ("after", f"case{k:02d}.saved.xlsx")):  # fmt: skip
            path = result / "artifacts" / saved
            if path.exists():
                (FILES / f"{name}.{stage}.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_refresh.py), builds the pivot table, saves a copy (kept stripped as",
        "  tests/files/pivot_refresh/<case>.before.xlsx), copies the changed source over the",
        "  pivot's source, refreshes the pivot table and saves an .xlsx copy (<case>.after.xlsx)",
    ]
    return apply_job.read(SUITE, "capture/pivot_refresh.py", method, job, result, _steps(), records)


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_refresh.tsv``, from the kept Windows copies."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (name, case) in enumerate(CASES.items()):
        base = FILES / f"{name}.before.xlsx"
        src, out = CONTAINER / f"xlio_pivot_in{k}.xlsx", CONTAINER / f"xlio_pivot_out{k}.xlsx"
        if not base.exists():
            lines.append("\t".join([name, "refused", "", "no Windows copy"]))
            continue
        src.write_bytes(base.read_bytes())
        out.unlink(missing_ok=True)
        a, b = _quoted(src.name), _quoted(out.name)
        ref = _ref(case["before"])
        changes = ["Next"] + (["Next2"] if case.get("again") else [])
        try:
            body = "".join(
                f"copy range range {_quoted(ref)} of worksheet {_quoted(sheet)} of wb "
                'destination range "A1" of worksheet "Data" of wb\n'
                'refresh table (pivot table 1 of worksheet "Pivot" of wb)\n'
                for sheet in changes
            )
            scripts = [
                'tell application "Microsoft Excel"\nset display alerts to false\n'
                f"open workbook workbook file name {_quoted(str(src))}\nend tell\ndelay 1",
                f'tell application "Microsoft Excel"\nset wb to active workbook\n{body}end tell',
                'tell application "Microsoft Excel" to save workbook as active workbook '
                f"filename {_quoted(str(out))} file format workbook normal file format",
            ]
            why = ""
            for script in scripts:
                done = _osascript(script)
                if done.returncode:
                    why = _one_line(done.stderr)
                    break
            if why or not out.exists():
                lines.append("\t".join([name, "refused", "", (why or "no copy")[:300]]))
            else:
                lines += ["\t".join([name, *r]) for r in records(out.read_bytes())]
        finally:
            _osascript('tell application "Microsoft Excel"\n'
                       f"if exists workbook {a} then close workbook {a} saving no\n"
                       f"if exists workbook {b} then close workbook {b} saving no\n"
                       "set display alerts to true\nend tell")  # fmt: skip
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(name, flush=True)
    head = [
        f"# suite: {SUITE} (capture/pivot_refresh.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's copy kept from the Windows job "
        "(tests/files/pivot_refresh/<case>.before.xlsx) opened, the changed source copied over "
        "the pivot's source and the pivot table refreshed through AppleScript (copy range, "
        "refresh table), and an .xlsx copy saved",
        "\t".join(apply_job.COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
