"""What Excel writes building a pivot table beside other cells, and refreshing one flagged outline.

    uv run python -m capture.pivot_build write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_build read JOB_DIR RESULT_DIR  # windows/pivot_build.tsv
    uv run python -m capture.pivot_build mac                      # pivot_build.tsv

Three questions, on bases built as ``capture/pivot_refresh.py`` builds its own:

- **Fitting columns on update** (``useAutoFormatting``): Excel's builds in capture
  ``pivot_refresh`` leave it out where sheet ``Pivot`` holds a value in a column the table covers
  (cases ``shrink`` and ``grow``; capture ``pivot_create``, case ``two``'s second table). Cases
  ``below``, ``above``, ``right`` and ``far`` build ``basic``'s table at ``Pivot!A3`` with one value
  at ``A20``, ``B1``, ``H3`` or ``H20``.
- **A count's number format** (case ``count``): ``fmt``'s table with a count of a field with a
  number format.
- **A refresh of a compact table flagged ``outline="1"``** (cases ``outline`` and
  ``outline_nest``): the table Excel built in capture ``pivot_refresh`` (cases ``basic`` and
  ``nest``, ``tests/files/pivot_refresh/<case>.before.xlsx``) with ``outline="1"
  outlineData="1"`` added to its definition, as the tables Excel for Windows' Insert > PivotTable
  dialog makes in other builds carry them; ``Next`` copied over ``Data`` and the table refreshed.

On Windows the job's ``pivot_table`` builds (``PT``, object model) or ``copy_range`` and
``refresh_pivot`` refresh, and an ``.xlsx`` copy is saved, operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md.
On the Mac (refreshes only: Excel for Mac's AppleScript makes no pivot table) each ``outline``
case's base is opened, ``Next`` copied over ``Data`` and the table refreshed through AppleScript
(``copy range``, ``refresh table``), and a copy saved. Recorded per case: the pivot parts and
sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them.
"""

from __future__ import annotations

import datetime
import io
import re
import zipfile
from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_refresh
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _osascript, _quoted

SUITE = "pivot_build"
FILES = pivot_refresh.FILES


def _build(case: str, **fields: Any) -> dict[str, object]:
    spec = pivot_refresh.CASES[case]
    build: dict[str, object] = {
        "op": "pivot_table", "source": f"Data!{pivot_refresh._ref(spec['before'])}",
        "destination": "Pivot!A3", "name": "PT", "rows": spec["rows"],
        "values": [{"field": f, "function": fn} for f, fn in spec["values"]],
    }  # fmt: skip
    if spec["cols"]:
        build["columns"] = spec["cols"]
    return {**build, **fields}


# case: (pivot_refresh's base, the cells of sheet Pivot or None to keep the base's, steps)
CASES: dict[str, tuple[str, dict[str, str] | None, list[dict[str, object]]]] = {
    "below": ("basic", {"A20": "x"}, [_build("basic")]),
    "above": ("basic", {"B1": "x"}, [_build("basic")]),
    "right": ("basic", {"H3": "x"}, [_build("basic")]),
    "far": ("basic", {"H20": "x"}, [_build("basic")]),
    "count": ("fmt", {}, [_build("fmt", values=[{"field": "Amount", "function": "count"}])]),
    "outline": ("basic", None, [
        {"op": "copy_range", "range": f"Next!{pivot_refresh._ref(pivot_refresh.BASIC)}",
         "destination": "Data!A1"},
        {"op": "refresh_pivot", "pivot": "PT"}]),
    "outline_nest": ("nest", None, [
        {"op": "copy_range", "range": f"Next!{pivot_refresh._ref(pivot_refresh.NEST)}",
         "destination": "Data!A1"},
        {"op": "refresh_pivot", "pivot": "PT"}]),
}  # fmt: skip
OUTLINE = ("outline", "outline_nest")


def flagged(data: bytes) -> bytes:
    """A workbook with its pivot table's definition flagged ``outline="1" outlineData="1"``."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            part = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                part, n = re.subn(rb'(\sindent="\d+")', rb'\1 outline="1" outlineData="1"', part,
                                  count=1)  # fmt: skip
                assert n == 1
            dst.writestr(info, part)
    return out.getvalue()


def bases(folder: Path) -> dict[str, Path]:
    """Each case's base: pivot_refresh's with its own cells, or the outline template."""
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case, (base, cells, _) in CASES.items():
        out[case] = folder / f"pivot_build_{case}.xlsx"
        if cells is None:
            out[case].write_bytes(flagged((FILES / f"{base}.before.xlsx").read_bytes()))
        else:
            pivot_refresh._book(out[case], {**pivot_refresh.CASES[base], "cells": cells})
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: steps for case, (_, _, steps) in CASES.items()}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, build a pivot table by the object model, or copy a changed "
        "source over a pivot table's source and refresh it, and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_build.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_build.py), builds a pivot table (pivot_table) or copies a changed",
        "  source over the pivot's source and refreshes it (copy_range, refresh_pivot), and",
        "  saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_build.py", method, job, result, _steps(),
                          pivot_refresh.records)  # fmt: skip


def mac() -> Path:
    """The Mac capture of the outline cases: ``tests/captures/pivot_build.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, case in enumerate(OUTLINE):
        base = CASES[case][0]
        src, out = CONTAINER / f"xlio_build_in{k}.xlsx", CONTAINER / f"xlio_build_out{k}.xlsx"
        src.write_bytes(flagged((FILES / f"{base}.before.xlsx").read_bytes()))
        out.unlink(missing_ok=True)
        a, b = _quoted(src.name), _quoted(out.name)
        ref = pivot_refresh._ref(pivot_refresh.CASES[base]["before"])
        try:
            scripts = [
                'tell application "Microsoft Excel"\nset display alerts to false\n'
                f"open workbook workbook file name {_quoted(str(src))}\nend tell\ndelay 1",
                'tell application "Microsoft Excel"\nset wb to active workbook\n'
                f'copy range range {_quoted(ref)} of worksheet "Next" of wb '
                'destination range "A1" of worksheet "Data" of wb\n'
                'refresh table (pivot table 1 of worksheet "Pivot" of wb)\nend tell',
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
                lines.append("\t".join([case, "refused", "", (why or "no copy")[:300]]))
            else:
                lines += ["\t".join([case, *r]) for r in pivot_refresh.records(out.read_bytes())]
        finally:
            _osascript('tell application "Microsoft Excel"\n'
                       f"if exists workbook {a} then close workbook {a} saving no\n"
                       f"if exists workbook {b} then close workbook {b} saving no\n"
                       "set display alerts to true\nend tell")  # fmt: skip
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    head = [
        f"# suite: {SUITE} (capture/pivot_build.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each outline case's base (the copy kept "
        "from capture pivot_refresh's Windows job, its pivot table flagged outline) opened, the "
        "changed source copied over the pivot's source and the pivot table refreshed through "
        "AppleScript (copy range, refresh table), and an .xlsx copy saved",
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
