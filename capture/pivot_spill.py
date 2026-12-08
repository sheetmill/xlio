"""What Excel writes when a refresh would grow a pivot table over a cell holding a value.

    uv run python -m capture.pivot_spill write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_spill read JOB_DIR RESULT_DIR  # windows/pivot_spill.tsv
    uv run python -m capture.pivot_spill mac                      # pivot_spill.tsv

As ``capture/pivot_refresh.py`` (its bases, its steps, its kept workbooks, here in
``tests/files/pivot_spill/``), for tables that a refresh grows from A3:D7 to A3:E10 over a value
in the way: E4 (a column further), A9 (a row further), or E9 (both). Recorded per case: what
``capture/pivot_refresh.py`` records, with each cell's ``vm``, and the metadata and rich value
parts whole.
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
from capture.fixtures import strip
from capture.paths import write_capture
from capture.pivot_load import anonymous
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _osascript, _quoted

SUITE = "pivot_spill"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / "pivot_spill"
_BASE = {"before": pivot_refresh.SHRINK_AFTER, "after": pivot_refresh.SHRINK, "rows": ["Region"],
         "cols": ["Product"], "values": [("Amount", "sum")]}  # fmt: skip
CASES: dict[str, dict[str, Any]] = {
    "column": {**_BASE, "cells": {"E4": "in the way", "A20": "below"}},
    "row": {**_BASE, "cells": {"A9": "in the way"}},
    "corner": {**_BASE, "cells": {"E9": 7}},
}


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for name, case in CASES.items():
        out[name] = folder / f"pivot_spill_{name}.xlsx"
        _book(out[name], case)
    return out


def _book(path: Path, case: dict[str, Any]) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    pivot_refresh._write(wb, wb.add_worksheet("Data"), case["before"], {})
    pivot_refresh._write(wb, wb.add_worksheet("Next"), case["after"], {})
    pivot = wb.add_worksheet("Pivot")
    for ref, value in case["cells"].items():
        pivot.write(ref, value)
    wb.close()


def _steps() -> dict[str, list[dict[str, object]]]:
    out: dict[str, list[dict[str, object]]] = {}
    for k, (name, case) in enumerate(CASES.items()):
        ref = pivot_refresh._ref(case["before"])
        out[name] = [
            {"op": "pivot_table", "source": f"Data!{ref}", "destination": "Pivot!A3", "name": "PT",
             "rows": case["rows"], "columns": case["cols"],
             "values": [{"field": f, "function": fn} for f, fn in case["values"]]},
            {"op": "save_as", "name": f"case{k:02d}.before.xlsx", "format": "xlsx"},
            {"op": "copy_range", "range": f"Next!{ref}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]  # fmt: skip
    return out


def records(data: bytes) -> list[list[str]]:
    """``capture/pivot_refresh.py``'s records, each Pivot cell's ``vm``, the rich value parts."""
    out = pivot_refresh.records(data)
    with zipfile.ZipFile(io.BytesIO(anonymous(data))) as z:
        names = z.namelist()
        sheet = "xl/worksheets/sheet3.xml"  # Pivot, the third sheet
        xml = z.read(sheet).decode() if sheet in names else ""
        for m in re.finditer(r'<c r="([A-Z]+\d+)"[^>]*\bvm="(\d+)"', xml):
            out.append(["vm", m[1], m[2]])
        for name in sorted(names):
            rich = name == "xl/metadata.xml" or name.startswith("xl/richData/")
            if rich and not name.endswith(".rels"):
                out.append(["part", name, _one_line(z.read(name).decode())])
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, build a pivot table and save a copy, copy a changed source "
        "over the pivot's source so that the table would grow over a value, refresh it and save"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_spill.tsv``, its job, and the kept workbooks."""
    FILES.mkdir(parents=True, exist_ok=True)
    for k, name in enumerate(CASES):
        for stage, saved in (("before", f"case{k:02d}.before.xlsx"),
                             ("after", f"case{k:02d}.saved.xlsx")):  # fmt: skip
            path = result / "artifacts" / saved
            if path.exists():
                (FILES / f"{name}.{stage}.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_spill.py), builds the pivot table, saves a copy (kept stripped as",
        "  tests/files/pivot_spill/<case>.before.xlsx), copies the changed source over the",
        "  pivot's source, refreshes the pivot table and saves an .xlsx copy (<case>.after.xlsx)",
    ]
    return apply_job.read(SUITE, "capture/pivot_spill.py", method, job, result, _steps(), records)


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_spill.tsv``, from the kept Windows copies."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (name, case) in enumerate(CASES.items()):
        base = FILES / f"{name}.before.xlsx"
        src, out = CONTAINER / f"xlio_spill_in{k}.xlsx", CONTAINER / f"xlio_spill_out{k}.xlsx"
        if not base.exists():
            lines.append("\t".join([name, "refused", "", "no Windows copy"]))
            continue
        src.write_bytes(base.read_bytes())
        out.unlink(missing_ok=True)
        a, b = _quoted(src.name), _quoted(out.name)
        ref = pivot_refresh._ref(case["before"])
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
        f"# suite: {SUITE} (capture/pivot_spill.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's copy kept from the Windows job "
        "(tests/files/pivot_spill/<case>.before.xlsx) opened, the changed source copied over the "
        "pivot's source and the pivot table refreshed through AppleScript (copy range, refresh "
        "table), and an .xlsx copy saved",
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
