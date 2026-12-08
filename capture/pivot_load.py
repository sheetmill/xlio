"""What Excel does on opening a pivot table whose cache asks for a refresh, or is stale.

    uv run python -m capture.pivot_load base-write JOB_ID OUT_DIR   # Excel builds the base pivot
    uv run python -m capture.pivot_load base-read JOB_DIR RESULT_DIR  # files/excel/pivot_base.xlsx
    uv run python -m capture.pivot_load write JOB_ID OUT_DIR GROUP  # main, or one case alone
    uv run python -m capture.pivot_load read JOB_DIR RESULT_DIR     # windows/pivot_load*.tsv
    uv run python -m capture.pivot_load shown-write JOB_ID OUT_DIR CASE  # one case, alerts on
    uv run python -m capture.pivot_load shown-read JOB_DIR RESULT_DIR    # windows/pivot_shown_*.tsv
    uv run python -m capture.pivot_load mac GROUP                   # captures/pivot_load*.tsv
    uv run python -m capture.pivot_load mac-shown CASE              # captures/pivot_shown_*.tsv

The base is built by Excel for Windows: XlsxWriter writes sheet ``Data`` (A1:C7: ``Region``,
``Item``, ``Amount``, six rows) and an empty sheet ``Pivot``; the job's ``pivot_table`` adds a
pivot table at ``Pivot!A3`` from ``Data!A1:C7`` (rows ``Region``, values the sum of ``Amount``)
as Insert > PivotTable records it, through the operation listed at
https://github.com/sheetmill/sheetmill/blob/2aa0ec859c71790129d2a35764f50f8f05d35204/docs/capture-jobs.md,
and saves an ``.xlsx`` copy, stripped as ``capture/fixtures.py`` strips Excel's copies. The job's
result is kept as ``tests/captures/windows/pivot_base.tsv`` (the step's result and the base's
SHA-256) beside its job. A pivot cache names the account that last refreshed it
(``refreshedBy``): the base, and every record taken from a saved copy, holds ``user`` there.

Each case (:data:`CASES`) is the base changed in the ways its name lists, from these:
``stale`` (``Data!C2`` 10 written as 1000, the pivot's cells and cache left as they were);
``item`` (``Data!A7`` ``East`` written as ``South``, a region the cache does not hold); ``flag``
(the cache definition's ``refreshOnLoad="1"``, Excel's "Refresh data when opening the file");
``no records`` (the records part removed with its relationship and content type, the cache's
``r:id`` dropped and ``saveData="0"`` set, as Excel writes a cache saved without its data);
``no cells`` (the pivot's rendered cells, ``Pivot!A3:B7``, removed from the sheet); ``no
lines`` (the pivot's row and column items, ``rowItems`` and ``colItems``, removed); ``no items``
(the row field's items removed as well); ``bare`` (no records, no cells, no items or lines, and
the cache's shared items emptied: a definition nothing has computed); ``small`` (the pivot's
location ``A3:B4``). Excel opens each case with alerts off; while it is open, the values of
``Pivot!A1:C10`` are read at once and again 30 s later (on Windows across a ``press_keys`` step
of waits only, which lets Excel go on with its own work), then the workbook's saved flag, and
an ``.xlsx`` copy is saved; ``press_keys`` is the operation listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md.
On Windows the cases that keep the pivot's lines run in one job
(``main``) and each other case in a job of its own, since Excel may stop while opening one; a
``quiet`` job opens ``flag`` and ``stale flag`` and reads them once, sending no keys.
Recorded per case: the values and flag read while open (``open``); from the copy, the cache
definition, its records and the pivot table parts whole (``part``; the cache's ``refreshedDate``
as ``base`` when it is the base's, else ``new``), the cells of ``Pivot!A1:C10`` as xlio reads them
(``cell``) and the workbook's ``pivotCaches`` (``book``). On the Mac, too, every case but the
``main`` ones runs in an Excel of its own (an Excel started again after quitting opened a case
differently). A case Excel quit while opening is
recorded as ``Excel quit`` on the Mac, and on Windows by the job's status and error.

``shown`` asks whether Excel shows anything when it opens a case: on Windows a job of one case
opened with alerts on (a box Excel shows stops the job and is pictured in its result); on the Mac
the case opened as a double-click opens it (``open -a``, Launch Services), then Excel's windows
listed by System Events after 10 s, a sheet or dialog's texts recorded and dismissed with Escape,
and the workbook closed without saving.
"""

from __future__ import annotations

import datetime
import hashlib
import io
import json
import re
import subprocess
import sys
import time
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture.clear_ops import _one_line
from capture.csv_job import REQUIRES
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.fixtures import strip
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, control_workbook, excel_version
from capture.text_entry import _osascript, _quoted

SUITE = "pivot_load"
ROOT = Path(__file__).resolve().parent.parent
BASE = ROOT / "tests" / "files" / "excel" / "pivot_base.xlsx"
HEADER = ["Region", "Item", "Amount"]
ROWS = [
    ["East", "apples", 10],
    ["West", "pears", 20],
    ["East", "pears", 30],
    ["North", "apples", 40],
    ["West", "apples", 50],
    ["East", "plums", 60],
]
PIVOT = {
    "op": "pivot_table", "source": "Data!A1:C7", "destination": "Pivot!A3",
    "name": "PivotTable1", "rows": ["Region"], "values": [{"field": "Amount", "function": "sum"}],
}  # fmt: skip


_REFRESHED_BY = re.compile(rb'(\brefreshedBy=")[^"]*(")')


def anonymous(data: bytes) -> bytes:
    """``data``, a package, with every pivot cache's ``refreshedBy`` set to ``user``."""
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename.startswith("xl/pivotCache/pivotCacheDefinition"):
                body = _REFRESHED_BY.sub(rb"\1user\2", body)
            dst.writestr(info, body, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()


def _data(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    data = wb.add_worksheet("Data")
    data.write_row(0, 0, HEADER)
    for r, row in enumerate(ROWS, 1):
        data.write_row(r, 0, row)
    wb.add_worksheet("Pivot")
    wb.close()


def base_write(job_id: str, out: Path) -> Path:
    """The Windows job that builds the base: ``job.json`` and ``files/``."""
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    _data(folder / "files" / "data.xlsx")
    (folder / "files" / "control.xlsx").write_bytes(control_workbook(lambda wb: None))
    manifest = {
        "schema": 1, "job_id": job_id, "package": "xlio",
        "purpose": f"{SUITE}: build a pivot table from a range, as Insert > PivotTable records it, "
                   "and save an .xlsx copy (the base of the suite's cases)",
        "requires": REQUIRES, "limits": {"job_seconds": 600, "step_seconds": 120},
        "on_refused_open": "record", "control": "control.xlsx", "audit": False,
        "workbooks": [{"file": "data.xlsx", "steps": [
            {"op": "open"}, PIVOT, {"op": "save_as", "name": "pivot_base.xlsx", "format": "xlsx"},
        ]}],
    }  # fmt: skip
    (folder / "job.json").write_text(json.dumps(manifest, indent=2) + "\n")
    return folder


def base_read(job: Path, result: Path) -> Path:
    """``tests/files/excel/pivot_base.xlsx``, stripped, and ``windows/pivot_base.tsv``."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    manifest = (job / "job.json").read_bytes()
    if header["manifest_sha256"] != hashlib.sha256(manifest).hexdigest():
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    BASE.write_bytes(strip(anonymous((result / "artifacts" / "pivot_base.xlsx").read_bytes())))
    steps = outcome["workbooks"][0]["steps"]
    built = steps[1]  # open, pivot_table, save_as
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    lines = [
        "# suite: pivot_base",
        "# generator: capture/pivot_load.py",
        "# method: the job beside this file builds a pivot table with the job format's pivot_table",
        "#   and saves an .xlsx copy, kept stripped as tests/files/excel/pivot_base.xlsx",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        "kind\tvalue",
        "pivot_table\t" + json.dumps(built.get("result"), sort_keys=True),
        "base_sha256\t" + hashlib.sha256(BASE.read_bytes()).hexdigest(),
    ]
    windows = CAPTURES / "windows"
    write_capture(windows / "pivot_base.tsv", lines)
    (windows / "pivot_base.job.json").write_bytes(manifest)
    return BASE


CASES: dict[str, tuple[str, ...]] = {
    "control": (),
    "stale": ("stale",),
    "flag": ("flag",),
    "stale flag": ("stale", "flag"),
    "item flag": ("item", "flag"),
    "no records flag": ("stale", "no records", "flag"),
    "no cells flag": ("stale", "no cells", "flag"),
    "no lines flag": ("stale", "no cells", "no lines", "flag"),
    "no items flag": ("stale", "no cells", "no items", "flag"),
    "bare flag": ("stale", "bare", "flag"),
    "bare": ("stale", "bare"),
    "bare small flag": ("stale", "bare", "small", "flag"),
}
SHOWN = ("stale flag", "no items flag", "bare flag")
READ = "A1:C10"
REFS = [f"{c}{r}" for r in range(1, 11) for c in "ABC"]
CACHE = "xl/pivotCache/pivotCacheDefinition1.xml"
RECORDS = "xl/pivotCache/pivotCacheRecords1.xml"
TABLE = "xl/pivotTables/pivotTable1.xml"


def _sub(pattern: bytes, new: bytes, body: bytes) -> bytes:
    out, n = re.subn(pattern, new, body, count=1)
    if n != 1:
        raise SystemExit(f"the base no longer holds {pattern!r}")
    return out


def variant(base: bytes, changes: tuple[str, ...]) -> bytes:
    """The base package with ``changes`` made (the module's docstring lists them)."""
    with zipfile.ZipFile(io.BytesIO(base)) as src:
        parts = {i.filename: src.read(i) for i in src.infolist()}
    if "stale" in changes:
        sheet = parts["xl/worksheets/sheet1.xml"]
        parts["xl/worksheets/sheet1.xml"] = _sub(
            rb'<c r="C2"><v>10</v>', b'<c r="C2"><v>1000</v>', sheet
        )
    if "item" in changes:
        sheet, sst = parts["xl/worksheets/sheet1.xml"], parts["xl/sharedStrings.xml"]
        parts["xl/worksheets/sheet1.xml"] = _sub(
            rb'<c r="A7" t="s"><v>3</v>', b'<c r="A7" t="s"><v>12</v>', sheet
        )
        sst = _sub(rb'uniqueCount="12"', b'uniqueCount="13"', sst)
        parts["xl/sharedStrings.xml"] = _sub(rb"</sst>", b"<si><t>South</t></si></sst>", sst)
    cache, table = parts[CACHE], parts[TABLE]
    if "no records" in changes or "bare" in changes:
        del parts[RECORDS], parts["xl/pivotCache/_rels/pivotCacheDefinition1.xml.rels"]
        types = parts["[Content_Types].xml"]
        parts["[Content_Types].xml"] = _sub(
            rb'<Override PartName="/xl/pivotCache/pivotCacheRecords1.xml"[^>]*/>', b"", types
        )
        cache = _sub(rb' r:id="rId1"', b' saveData="0"', cache)
    if "no cells" in changes or "bare" in changes:
        pivot = parts["xl/worksheets/sheet2.xml"]
        pivot = _sub(rb'<dimension ref="A3:B7"/>', b'<dimension ref="A1"/>', pivot)
        parts["xl/worksheets/sheet2.xml"] = _sub(
            rb"<sheetData>.*</sheetData>", b"<sheetData/>", pivot
        )
    if "bare" in changes:
        cache = re.sub(
            rb"<sharedItems\b[^>]*/>|<sharedItems\b.*?</sharedItems>", b"<sharedItems/>", cache
        )
    if "no items" in changes or "bare" in changes:
        table = _sub(
            rb'<pivotField axis="axisRow" showAll="0"><items count="4">.*?</items></pivotField>',
            b'<pivotField axis="axisRow" showAll="0"/>',
            table,
        )
    if {"no lines", "no items", "bare"} & set(changes):
        table = _sub(rb"<rowItems\b.*?</rowItems><colItems\b.*?</colItems>", b"", table)
    if "small" in changes:
        table = _sub(rb'<location ref="A3:B7"', b'<location ref="A3:B4"', table)
    if "flag" in changes:
        cache = _sub(rb" refreshedBy=", b' refreshOnLoad="1" refreshedBy=', cache)
    parts[CACHE], parts[TABLE] = cache, table
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for name, body in parts.items():
            dst.writestr(name, body)
    return out.getvalue()


_REFRESHED_DATE = re.compile(r'\brefreshedDate="([^"]*)"')


def records(data: bytes) -> list[list[str]]:
    """The copy's pivot parts, ``Pivot!A1:C10`` as xlio reads it, and ``pivotCaches``."""
    import xlio

    with zipfile.ZipFile(io.BytesIO(anonymous(data))) as z:
        names = set(z.namelist())
        texts = {
            n: z.read(n).decode() for n in (CACHE, RECORDS, TABLE, "xl/workbook.xml") if n in names
        }
    with zipfile.ZipFile(BASE) as z:
        base_date = _REFRESHED_DATE.search(z.read(CACHE).decode())
    out = []
    for name in (CACHE, RECORDS, TABLE):
        xml = texts.get(name)
        if xml is not None:
            date = _REFRESHED_DATE.search(xml)
            if date:
                mark = "base" if base_date and date[1] == base_date[1] else "new"
                xml = xml[: date.start(1)] + mark + xml[date.end(1) :]
        out.append(["part", name, _one_line(xml) if xml is not None else "absent"])
    with xlio.open(io.BytesIO(data)) as book:
        names = [sheet.name for sheet in book]
        if "Pivot" not in names:
            out.append(["book", "sheets", " ".join(names)])
            return out
        cells = {f"{'ABC'[c.column - 1]}{c.row}": c for c in book["Pivot"].cells() if c.column <= 3}
        for ref in REFS:
            cell = cells.get(ref)
            out.append(["cell", ref, repr(cell.value) if cell is not None else "absent"])
    m = re.search(r"<pivotCaches>.*?</pivotCaches>", texts["xl/workbook.xml"])
    out.append(["book", "pivotCaches", m[0] if m else "absent"])
    return out


def _built(folder: Path, cases: list[str]) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    built = {}
    for k, case in enumerate(cases):
        built[case] = folder / f"case{k:02d}.base.xlsx"
        built[case].write_bytes(variant(BASE.read_bytes(), CASES[case]))
    return built


_WAIT = {"op": "press_keys", "keys": [{"wait": 5}] * 6}  # 30 s for Excel to go on
_STEPS = [
    {"op": "read", "range": f"Pivot!{READ}", "props": ["value2"]},
    _WAIT,
    {"op": "read", "range": f"Pivot!{READ}", "props": ["value2"]},
    {"op": "workbook", "get": ["saved"]},
]
SOLO = [c for c in CASES if {"no lines", "no items", "bare"} & set(CASES[c])]
MAIN = [c for c in CASES if c not in SOLO]


QUIET = ["flag", "stale flag"]


def _cases(group: str) -> list[str]:
    return MAIN if group == "main" else QUIET if group == "quiet" else [group]


def _steps(group: str) -> list[dict[str, object]]:
    """Each case's steps; ``quiet``: read once, no keys or wait (Excel's window not brought up)."""
    return [_STEPS[0], _STEPS[3]] if group == "quiet" else _STEPS


def _suite(group: str) -> str:
    return SUITE if group == "main" else f"{SUITE}_{group.replace(' ', '_')}"


def windows_write(job_id: str, out: Path, group: str) -> Path:
    """A Windows job: ``main`` (the cases that keep the pivot's lines), one other case alone, or
    ``quiet`` (``flag`` and ``stale flag`` read once at opening, with no keys sent).

    Each case is opened, ``Pivot!A1:C10`` read at once and again 30 s later (a ``press_keys`` of
    waits only), the saved flag read, and an ``.xlsx`` copy saved.
    """
    cases = _cases(group)
    if group not in ("main", "quiet", *SOLO):
        raise SystemExit(f"a group is main or one of {SOLO}")
    purpose = (
        f"{_suite(group)}: open a workbook holding a pivot table whose cache is stale or asks "
        "for a refresh on opening, read its cells at once and 30 s later, read its saved flag, "
        "and save an .xlsx copy"
    )
    built = _built(out / f"{job_id}.bases", cases)
    return apply_job.write(job_id, out, purpose, dict.fromkeys(cases, _steps(group)), built)


def _shown_value(cell: dict[str, str]) -> str:
    """A cell of a ``read`` step's ``value2`` grid as the Mac capture writes it."""
    kind = cell.get("t")
    if kind == "empty":
        return ""
    if kind == "number":
        return repr(float(cell["repr"]))
    return str(cell.get("v", cell))


def _grid(prefix: str, grid: list[list[dict[str, str]]]) -> list[list[str]]:
    return [
        ["open", f"{prefix} row {r}", "\t".join(_shown_value(v) for v in row).rstrip("\t")]
        for r, row in enumerate(grid, 1)
    ]


def _opened(steps: list[dict[str, object]]) -> list[list[str]]:
    """The records of a case's steps while open (after ``open``: read, wait, read, saved)."""
    out = []
    reads = [st for st in steps if isinstance(st.get("result"), dict) and "value2" in st["result"]]  # type: ignore[operator]
    for prefix, st in zip(("at once", "after 30 s"), reads, strict=False):
        out += _grid(prefix, st["result"]["value2"])  # type: ignore[index]
    for st in steps:
        result = st.get("result")
        if isinstance(result, dict) and "saved" in result:
            out.append(["open", "saved", str(result["saved"])])
    return out


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/<suite>.tsv`` and its job, for any of the suite's jobs.

    A job that did not end ok (Excel stopped while a case was open) is recorded as it ended:
    its status, each step's status, the error, and the records of the copy where one was saved.
    """
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    manifest = json.loads((job / "job.json").read_text(encoding="utf-8"))
    suite = manifest["purpose"].split(":", 1)[0]
    group = next(g for g in ("main", "quiet", *SOLO) if _suite(g) == suite)
    cases = _cases(group)
    method = [
        "method: the job beside this file opens a copy of each case's base (built by",
        "  capture/pivot_load.py from tests/files/excel/pivot_base.xlsx) with alerts off,",
        "  reads Pivot!A1:C10 (Value2) at once and 30 s later and the workbook's Saved flag,",
        "  and saves an .xlsx copy",
    ]
    if outcome.get("status") == "ok":

        def case_records(case: str, data: bytes) -> list[list[str]]:
            k = cases.index(case)
            return _opened(outcome["workbooks"][k]["steps"]) + records(data)

        return apply_job.read(
            suite, "capture/pivot_load.py", method, job, result,
            dict.fromkeys(cases, _steps(group)), records, case_records=case_records,
        )  # fmt: skip
    return _ended(suite, method, job, result, outcome, cases)


def _ended(
    suite: str,
    method: list[str],
    job: Path,
    result: Path,
    outcome: dict[str, object],
    cases: list[str],
) -> Path:
    header = outcome["header"]
    manifest = (job / "job.json").read_bytes()
    if header["manifest_sha256"] != hashlib.sha256(manifest).hexdigest():  # type: ignore[index]
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    rows = [["", "job", "status", str(outcome.get("status"))]]
    error = outcome.get("error")
    if isinstance(error, dict):
        rows.append(["", "job", "error", f"{error.get('step')}: {error.get('message')}"])
    cleanup = outcome.get("cleanup")
    if isinstance(cleanup, dict) and "excel_exited" in cleanup:
        rows.append(["", "job", "excel_exited", str(cleanup["excel_exited"])])
    for case, wb in zip(cases, outcome.get("workbooks") or [], strict=False):  # type: ignore[call-overload]
        for k, st in enumerate(wb["steps"]):
            text = st["status"]
            if st.get("error"):
                text += " " + str(st["error"].get("message"))
            rows.append([case, "step", str(k), text])
        rows += [[case, *r] for r in _opened(wb["steps"])]
        saved = result / "artifacts" / apply_job._saved(cases.index(case))
        if saved.exists():
            rows += [[case, *r] for r in records(saved.read_bytes())]
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    lines = [
        f"# suite: {suite}",
        "# generator: capture/pivot_load.py",
        *("# " + line for line in method),
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        "\t".join(apply_job.COLUMNS),
        *("\t".join(r) for r in rows),
    ]
    windows = CAPTURES / "windows"
    write_capture(windows / f"{suite}.tsv", lines)
    (windows / f"{suite}.job.json").write_bytes(manifest)
    return windows / f"{suite}.tsv"


def shown_write(job_id: str, out: Path, case: str) -> Path:
    """A Windows job of one case opened with alerts on, then closed without saving."""
    if case not in SHOWN:
        raise SystemExit(f"a shown case is one of {SHOWN}")
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    (folder / "files" / "case.xlsx").write_bytes(variant(BASE.read_bytes(), CASES[case]))
    (folder / "files" / "control.xlsx").write_bytes(control_workbook(lambda wb: None))
    manifest = {
        "schema": 1,
        "job_id": job_id,
        "package": "xlio",
        "purpose": f"pivot_shown: open a workbook holding a pivot table ({case}) with Excel's "
        "alerts on, to see whether Excel shows a box, read its cells, and close it unsaved",
        "requires": REQUIRES,
        "limits": {"job_seconds": 600, "step_seconds": 120},
        "on_refused_open": "record",
        "control": "control.xlsx",
        "audit": False,
        "workbooks": [
            {
                "file": "case.xlsx",
                "steps": [
                    {"op": "open", "alerts": True},
                    *_STEPS,
                    {"op": "close", "save": False},
                ],
            }
        ],
    }
    (folder / "job.json").write_text(json.dumps(manifest, indent=2) + "\n")
    return folder


def shown_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_shown_<case>.tsv`` (status, boxes, values) and its job."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    header = outcome["header"]
    manifest = (job / "job.json").read_bytes()
    if header["manifest_sha256"] != hashlib.sha256(manifest).hexdigest():
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    case = next(c for c in SHOWN if f"({c})" in json.loads(manifest)["purpose"])
    rows = [["status", "job", str(outcome.get("status"))]]
    for k, st in enumerate(outcome["workbooks"][0]["steps"] if outcome.get("workbooks") else []):
        result_text = json.dumps(st.get("result"), sort_keys=True)
        rows.append(["step", str(k), f"{st['status']} {result_text}"])
    for key in ("dialogs", "windows", "excel_tips", "notes"):
        if outcome.get(key):
            rows.append(["job", key, json.dumps(outcome[key], sort_keys=True)])
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    suite = "pivot_shown_" + case.replace(" ", "_")
    lines = [
        f"# suite: {suite}",
        "# generator: capture/pivot_load.py",
        f"# method: the job beside this file opens the case {case!r} (built by",
        "#   capture/pivot_load.py from tests/files/excel/pivot_base.xlsx) with alerts on, reads",
        "#   Pivot!A1:C10 and the",
        "#   Saved flag, and closes it unsaved",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        "kind\tindex\tvalue",
        *("\t".join(r) for r in rows),
    ]
    windows = CAPTURES / "windows"
    write_capture(windows / f"{suite}.tsv", lines)
    (windows / f"{suite}.job.json").write_bytes(manifest)
    return windows / f"{suite}.tsv"


_READ_OPEN = f"""tell application "Microsoft Excel"
set v to value of range "{READ}" of worksheet "Pivot" of active workbook
set s to saved of active workbook
end tell
set AppleScript's text item delimiters to tab
set out to (s as text)
repeat with r in v
set out to out & linefeed & ((contents of r) as text)
end repeat
return out"""


def _mac_value(text: str) -> str:
    try:
        return repr(float(text)) if text else ""
    except ValueError:
        return text


_PID: list[str] = []


def _excel_pid() -> str:
    found = subprocess.run(["pgrep", "-x", "Microsoft Excel"], capture_output=True, text=True)
    return found.stdout.strip()


def _excel_running() -> bool:
    """Whether the Excel that was running when the case was opened still runs."""
    pid = _excel_pid()
    return bool(pid) and (not _PID or pid == _PID[-1])


def _mac_read(prefix: str) -> tuple[str, list[list[str]]]:
    read = _osascript(_READ_OPEN)
    if read.returncode:
        return _one_line(read.stderr), []
    saved, *grid = read.stdout.rstrip("\n").split("\n")
    rows = [
        [
            "open",
            f"{prefix} row {r}",
            "\t".join(_mac_value(v) for v in line.split("\t")).rstrip("\t"),
        ]
        for r, line in enumerate(grid, 1)
    ]
    return "", [*rows, ["open", "saved", "True" if saved == "true" else "False"]]


def _mac_case(src: Path, out: Path) -> tuple[str, list[list[str]]]:
    """Open ``src``, read it at once and 30 s later, save ``out``; why it stopped, and records.

    Excel quitting while it opens the case stops it (``Excel quit``), before any later command
    would start Excel again.
    """
    name, copy = _quoted(src.name), _quoted(out.name)
    _PID[:] = [_excel_pid()]
    try:
        opened = _osascript(
            'tell application "Microsoft Excel"\nset display alerts to false\n'
            f"open workbook workbook file name {_quoted(str(src))}\nend tell\ndelay 3"
        )
        if not _excel_running():
            return "Excel quit", []
        if opened.returncode:
            return _one_line(opened.stderr), []
        why, first = _mac_read("at once")
        if why:
            return why, []
        time.sleep(30)
        if not _excel_running():
            return "Excel quit", []
        why, later = _mac_read("after 30 s")
        if why:
            return why, []
        rows = [r for r in first if r[1] != "saved"] + later
        done = _osascript(
            'tell application "Microsoft Excel" to save workbook as active '
            f"workbook filename {_quoted(str(out))} file format workbook normal file format"
        )
        return (_one_line(done.stderr) if done.returncode else ""), rows
    finally:
        if _excel_running():
            _osascript(
                'tell application "Microsoft Excel"\n'
                f"if exists workbook {name} then close workbook {name} saving no\n"
                f"if exists workbook {copy} then close workbook {copy} saving no\n"
                "set display alerts to true\nend tell"
            )


def _head(suite: str, action: str, method: str) -> list[str]:
    return [
        f"# suite: {suite} (capture/pivot_load.py {action}); "
        f"Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: {method}",
    ]


def mac(group: str) -> Path:
    """The Mac capture of ``main`` or one other case: ``tests/captures/<suite>.tsv``.

    Run each group in an Excel of its own: an Excel started again after it quit has opened a
    case differently.
    """
    cases = MAIN if group == "main" else [group]
    if group != "main" and group not in SOLO:
        raise SystemExit(f"a group is main or one of {SOLO}")
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, case in enumerate(cases):
        changes = CASES[case]
        src, out = CONTAINER / f"xlio_pivot_in{k}.xlsx", CONTAINER / f"xlio_pivot_out{k}.xlsx"
        src.write_bytes(variant(BASE.read_bytes(), changes))
        out.unlink(missing_ok=True)
        try:
            why, rows = _mac_case(src, out)
            if why or not out.exists():
                lines.append("\t".join([case, "refused", "", (why or "no copy")[:300]]))
            else:
                lines += ["\t".join([case, *r]) for r in rows + records(out.read_bytes())]
        finally:
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    head = _head(
        _suite(group),
        f"mac {group}",
        "each case's base built by capture/pivot_load.py from "
        "tests/files/excel/pivot_base.xlsx, opened with alerts off, Pivot!A1:C10 and the "
        "saved flag read while open, and an .xlsx copy saved",
    )
    path = CAPTURES / f"{_suite(group)}.tsv"
    write_capture(path, [*head, "\t".join(apply_job.COLUMNS), *lines])
    return path


_WINDOWS_SEEN = """tell application "System Events" to tell process "Microsoft Excel"
set out to ""
repeat with w in windows
set out to out & "window" & tab & (name of w as text) & tab & (subrole of w as text) & linefeed
repeat with t in (static texts of w)
set out to out & "text" & tab & (value of t as text) & linefeed
end repeat
repeat with s in sheets of w
set out to out & "sheet" & tab & (name of s as text) & linefeed
repeat with t in (static texts of s)
set out to out & "text" & tab & (value of t as text) & linefeed
end repeat
repeat with b in (buttons of s)
set out to out & "button" & tab & (name of b as text) & linefeed
end repeat
end repeat
end repeat
return out
end tell"""


def mac_shown(shown: str) -> Path:
    """A case of :data:`SHOWN` opened as a double-click opens it; what Excel shows."""
    if shown not in SHOWN:
        raise SystemExit(f"a shown case is one of {SHOWN}")
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, case in enumerate([shown]):
        src = CONTAINER / f"xlio_pivot_shown{k}.xlsx"
        src.write_bytes(variant(BASE.read_bytes(), CASES[case]))
        try:
            _PID[:] = [_excel_pid()]
            subprocess.run(["open", "-a", "Microsoft Excel", str(src)], check=True, timeout=60)
            time.sleep(10)
            if not _excel_running():
                lines.append("\t".join([case, "excel", "quit"]))
                continue
            seen = _osascript(_WINDOWS_SEEN)
            rows = [line.split("\t", 1) for line in seen.stdout.splitlines() if line]
            if seen.returncode:
                rows.append(["error", _one_line(seen.stderr)])
            if any(r[0] == "sheet" or (r[0] == "window" and "Dialog" in r[-1]) for r in rows):
                _osascript('tell application "System Events" to key code 53')  # Escape
                time.sleep(2)
            read = _osascript(_READ_OPEN)
            rows += [["open", line] for line in read.stdout.rstrip("\n").split("\n")]
            if read.returncode:
                rows.append(["error", _one_line(read.stderr)])
            lines += ["\t".join([case, r[0], r[1] if len(r) > 1 else ""]) for r in rows]
        finally:
            if _excel_running():
                _osascript(
                    'tell application "Microsoft Excel"\n'
                    f"if exists workbook {_quoted(src.name)} then close workbook "
                    f"{_quoted(src.name)} saving no\nend tell"
                )
            src.unlink(missing_ok=True)
        print(case, flush=True)
    suite = "pivot_shown_" + shown.replace(" ", "_")
    head = _head(
        suite,
        f"mac-shown {shown}",
        "each case opened by Launch Services (open -a), "
        "Excel's windows listed by System Events after 10 s, a sheet or dialog dismissed "
        "with Escape, Pivot!A1:C10 and the saved flag read, and closed without saving",
    )
    path = CAPTURES / f"{suite}.tsv"
    write_capture(path, [*head, "case\tkind\tvalue", *lines])
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "base-write": (base_write, ["job_id", "out:path"], "write the base's Windows job folder"),
        "base-read": (base_read, ["job:path", "result:path"], "keep the base from its result"),
        "write": (windows_write, ["job_id", "out:path", "group*"], "a Windows job folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the cases' Windows result"),
        "shown-write": (shown_write, ["job_id", "out:path", "case*"], "a case opened, alerts on"),
        "shown-read": (shown_read, ["job:path", "result:path"], "read a shown job's result"),
        "mac": (mac, ["group*"], "run main or one case in Excel for Mac"),
        "mac-shown": (mac_shown, ["case*"], "open a case in Excel for Mac by Launch Services"),
    })  # fmt: skip
