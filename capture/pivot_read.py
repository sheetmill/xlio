"""Pivot tables Excel builds in several shapes, and what ``GETPIVOTDATA`` gives on them.

    uv run python -m capture.pivot_read write JOB_ID OUT_DIR       # the Windows job
    uv run python -m capture.pivot_read read JOB_DIR RESULT_DIR    # windows/pivot_read.tsv
    uv run python -m capture.pivot_read mac                        # captures/pivot_read.tsv

XlsxWriter writes sheet ``Data`` (A1:D13: ``Region``, ``Item``, ``Quarter`` as numbers 1 to 4,
``Amount``) and empty sheets ``P1`` to ``P4`` and ``Gets``. On Windows the job's ``pivot_table``
(as listed at
https://github.com/sheetmill/sheetmill/blob/2aa0ec859c71790129d2a35764f50f8f05d35204/docs/capture-jobs.md)
builds four pivot tables at ``A3`` of each sheet (:data:`PIVOTS`): rows and columns; two row fields
and two data fields; a page field; a count. Then ``GETPIVOTDATA`` formulas (:data:`GETS`) are
written into ``Gets!A1:A10``, their values read while the workbook is open, and an ``.xlsx`` copy is
saved, kept as ``tests/files/excel/pivot_read.xlsx`` (stripped as ``capture/fixtures.py`` strips,
``refreshedBy`` set to ``user``). On the Mac that copy is opened, recalculated, the same cells read
and a copy saved. Recorded: each formula's value (``get``), each pivot table and cache part whole
(``part``), and each pivot sheet's cells as xlio reads them (``cell``).
"""

from __future__ import annotations

import contextlib
import datetime
import hashlib
import io
import json
import re
import sys
import zipfile
from pathlib import Path

from capture import cli
from capture.clear_ops import _one_line
from capture.csv_job import REQUIRES
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.fixtures import strip
from capture.paths import write_capture
from capture.pivot_load import anonymous
from capture.probe import CAPTURES, CONTAINER, control_workbook, excel_version
from capture.text_entry import _osascript, _quoted

SUITE = "pivot_read"
ROOT = Path(__file__).resolve().parent.parent
FILE = ROOT / "tests" / "files" / "excel" / "pivot_read.xlsx"
HEADER = ["Region", "Item", "Quarter", "Amount"]
ROWS = [
    ["East", "apples", 1, 10],
    ["West", "pears", 1, 20],
    ["East", "pears", 2, 30],
    ["North", "apples", 2, 40],
    ["West", "apples", 3, 50],
    ["East", "plums", 3, 60],
    ["North", "pears", 4, 70],
    ["East", "apples", 4, 80],
    ["West", "plums", 2, 90],
    ["North", "plums", 1, 100],
    ["East", "apples", 2, 110],
    ["West", "pears", 4, 120],
]
SOURCE = "Data!A1:D13"
PIVOTS = [
    {
        "destination": "P1!A3",
        "name": "Grid",
        "rows": ["Region"],
        "columns": ["Quarter"],
        "values": [{"field": "Amount", "function": "sum"}],
    },
    {
        "destination": "P2!A3",
        "name": "Nested",
        "rows": ["Region", "Item"],
        "values": [
            {"field": "Amount", "function": "sum"},
            {"field": "Amount", "function": "count"},
        ],
    },
    {
        "destination": "P3!A3",
        "name": "Paged",
        "rows": ["Item"],
        "filters": ["Quarter"],
        "values": [{"field": "Amount", "function": "sum"}],
    },
    {
        "destination": "P4!A3",
        "name": "Counted",
        "rows": ["Region"],
        "values": [{"field": "Item", "function": "count"}],
    },
]
GETS = [
    '=GETPIVOTDATA("Amount",P1!$A$3,"Region","East","Quarter",1)',
    '=GETPIVOTDATA("Amount",P1!$A$3)',
    '=GETPIVOTDATA("Sum of Amount",P1!$A$3,"Region","West")',
    '=GETPIVOTDATA("Amount",P1!$A$3,"region","EAST","Quarter","2")',
    '=GETPIVOTDATA("Amount",P1!$A$3,"Region","South")',
    '=GETPIVOTDATA("Sum of Amount",P2!$A$3,"Region","East","Item","apples")',
    '=GETPIVOTDATA("Count of Amount",P2!$A$3,"Region","East")',
    '=GETPIVOTDATA("Amount",P3!$A$3,"Item","pears")',
    '=GETPIVOTDATA("Item",P4!$A$3,"Region","North")',
    '=GETPIVOTDATA("Amount",P1!$A$3,"Quarter",4)',
]
PIVOT_SHEETS = ["P1", "P2", "P3", "P4"]


def _data(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    data = wb.add_worksheet("Data")
    data.write_row(0, 0, HEADER)
    for r, row in enumerate(ROWS, 1):
        data.write_row(r, 0, row)
    for name in [*PIVOT_SHEETS, "Gets"]:
        wb.add_worksheet(name)
    wb.close()


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job: the pivots built, the formulas written and read, a copy saved."""
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    _data(folder / "files" / "data.xlsx")
    (folder / "files" / "control.xlsx").write_bytes(control_workbook(lambda wb: None))
    steps: list[dict[str, object]] = [{"op": "open"}]
    steps += [{"op": "pivot_table", "source": SOURCE, **p} for p in PIVOTS]
    steps += [
        {"op": "write", "range": f"Gets!A1:A{len(GETS)}", "formulas": [[g] for g in GETS]},
        {"op": "read", "range": f"Gets!A1:A{len(GETS)}", "props": ["value2", "text"]},
        {"op": "save_as", "name": "pivot_read.xlsx", "format": "xlsx"},
    ]
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlio",
        "purpose": f"{SUITE}: build pivot tables in several shapes from a range, write "
        "GETPIVOTDATA formulas on them, read their values and save an .xlsx copy",
        "requires": REQUIRES,
        "limits": {"job_seconds": 900, "step_seconds": 120},
        "on_refused_open": "record",
        "control": "control.xlsx",
        "audit": False,
        "workbooks": [{"file": "data.xlsx", "steps": steps}],
    }
    (folder / "job.json").write_text(json.dumps(manifest, indent=2) + "\n")
    return folder


def records(data: bytes) -> list[list[str]]:
    """Each pivot table and cache part whole, and the pivot sheets' cells as xlio reads them."""
    import xlio

    out = []
    with zipfile.ZipFile(io.BytesIO(anonymous(data))) as z:
        for name in sorted(z.namelist()):
            if name.startswith(("xl/pivotTables/pivotTable", "xl/pivotCache/pivotCacheDef")):
                text = re.sub(
                    r'\brefreshedDate="[^"]*"', 'refreshedDate="*"', z.read(name).decode()
                )
                out.append(["part", name, _one_line(text)])
    with xlio.open(io.BytesIO(data)) as book:
        for sheet in PIVOT_SHEETS:
            for cell in book[sheet].cells():
                out.append(["cell", f"{sheet}!{cell.column},{cell.row}", repr(cell.value)])
    return out


def _value(cell: dict[str, str]) -> str:
    kind = cell.get("t")
    if kind == "number":
        return repr(float(cell["repr"]))
    return str(cell.get("v", ""))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_read.tsv``, its job, and ``files/excel/pivot_read.xlsx``."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    manifest = (job / "job.json").read_bytes()
    if header["manifest_sha256"] != hashlib.sha256(manifest).hexdigest():
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    steps = outcome["workbooks"][0]["steps"]
    built = [st["result"] for st in steps[1 : 1 + len(PIVOTS)]]
    read = steps[2 + len(PIVOTS)]["result"]
    saved = strip(anonymous((result / "artifacts" / "pivot_read.xlsx").read_bytes()))
    FILE.write_bytes(saved)
    rows = [["pivot", str(k), json.dumps(b, sort_keys=True)] for k, b in enumerate(built)]
    rows += [
        ["get", GETS[k], f"{_value(v[0])}\t{t[0] if isinstance(t[0], str) else t[0].get('v', '')}"]
        for k, (v, t) in enumerate(zip(read["value2"], read["text"], strict=True))
    ]
    rows += records(saved)
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    lines = [
        f"# suite: {SUITE}",
        "# generator: capture/pivot_read.py",
        "# method: the job beside this file builds the pivot tables, writes the GETPIVOTDATA",
        "#   formulas, reads their values (Value2, Text) and saves an .xlsx copy, kept stripped",
        "#   as tests/files/excel/pivot_read.xlsx",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        "kind\tindex\tvalue",
        *("\t".join(r) for r in rows),
    ]
    windows = CAPTURES / "windows"
    write_capture(windows / f"{SUITE}.tsv", lines)
    (windows / f"{SUITE}.job.json").write_bytes(manifest)
    return windows / f"{SUITE}.tsv"


_READ = f"""tell application "Microsoft Excel"
calculate full
set out to ""
repeat with k from 1 to {len(GETS)}
set c to range ("A" & k) of worksheet "Gets" of active workbook
set out to out & (value of c as text) & (ASCII character 9) & (string value of c as text) & linefeed
end repeat
return out
end tell"""


def mac() -> Path:
    """The Mac capture: Windows' copy opened, recalculated, read and saved."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    src, out = CONTAINER / "xlio_pivot_read.xlsx", CONTAINER / "xlio_pivot_read_out.xlsx"
    src.write_bytes(FILE.read_bytes())
    out.unlink(missing_ok=True)
    rows: list[list[str]] = []
    a, b = _quoted(src.name), _quoted(out.name)
    try:
        opened = _osascript(
            'tell application "Microsoft Excel"\nset display alerts to false\n'
            f"open workbook workbook file name {_quoted(str(src))}\nend tell\ndelay 3"
        )
        if opened.returncode:
            sys.exit(_one_line(opened.stderr))
        read = _osascript(_READ)
        if read.returncode:
            sys.exit(_one_line(read.stderr))
        for k, line in enumerate(read.stdout.rstrip("\n").split("\n")):
            value, _, shown = line.partition("\t")
            with contextlib.suppress(ValueError):
                value = repr(float(value))
            rows.append(["get", GETS[k], f"{value}\t{shown}"])
        done = _osascript(
            'tell application "Microsoft Excel" to save workbook as active workbook '
            f"filename {_quoted(str(out))} file format workbook normal file format"
        )
        if done.returncode:
            sys.exit(_one_line(done.stderr))
        rows += records(out.read_bytes())
    finally:
        _osascript(
            'tell application "Microsoft Excel"\n'
            f"if exists workbook {a} then close workbook {a} saving no\n"
            f"if exists workbook {b} then close workbook {b} saving no\n"
            "set display alerts to true\nend tell"
        )
        src.unlink(missing_ok=True)
        out.unlink(missing_ok=True)
    head = [
        f"# suite: {SUITE} (capture/pivot_read.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: tests/files/excel/pivot_read.xlsx "
        "(Excel for Windows' copy) opened with alerts off, recalculated in full, "
        "Gets!A1:A10 read, and an .xlsx copy saved",
        "kind\tindex\tvalue",
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + ["\t".join(r) for r in rows])
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the Mac capture on Windows' copy"),
    })  # fmt: skip
