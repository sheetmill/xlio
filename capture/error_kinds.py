"""Every error Excel holds, read while the workbook is open: its text and its ``ERROR.TYPE``.

    uv run python -m capture.error_kinds write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.error_kinds read JOB_DIR RESULT_DIR  # the Windows capture
    uv run python -m capture.error_kinds mac                      # the Mac twin
    uv run python -m capture.error_kinds current                  # what xlio reads for each row

Two errors can show one text (``errors_shown``: ``errorType`` 13 and 14 both show ``#CALC!``).
Each case is a workbook whose A1 holds an error in one of the forms a file can give it, with B1 =
``=A1``, C1 = ``=ERROR.TYPE(A1)``, D1 = ``=ISERROR(A1)``, E1 = ``=VALUETOTEXT(A1)`` and F1 =
``=ERROR.TYPE(B1)``, computed on opening, columns wide enough that no text is cut:

- ``rich <n> sub <s>``: A1 is ``#VALUE!`` with an error rich value of ``errorType`` n (0 to 25)
  and ``subType`` s (0 and 1 for every type; -1 for 10 and 3 for 13, as Excel writes them);
  ``rich 11 without subType`` and ``rich 18 sub 1, #PYTHON! keys``, the structures Excel itself
  writes for ``#UNKNOWN!`` and ``#PYTHON!`` (``csv_errors``' saved copies);
- ``rich errorType '<v>' sub 0``: an ``errorType`` past 25 or not a number (``ODD_TYPES``: up to
  2147483648, -1, a letter, empty, with spaces, a leading zero, a decimal point, a sign, an
  exponent);
- ``plain <code>``: A1 is ``<c t="e"><v>code</v></c>``, every code Excel defines and
  ``#EXTERNAL!``;
- ``csv <file> <field>``: ``csv_errors``' two files, each field read with ``ERROR.TYPE`` and
  ``ISERROR`` of it, ``=An`` and ``ERROR.TYPE`` of that.

Each row gives, read while the workbook is open: the text A1 and ``=A1`` show, ``ERROR.TYPE``
of each, ``ISERROR``, ``VALUETOTEXT`` (xlsx cases), and on Windows A1's ``Value2``. A file Excel
would repair is refused (error -50 on the Mac, a refused open on Windows).

The job format is sheetmill's, version 1:
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md
"""

from __future__ import annotations

import datetime
import hashlib
import io
import json
import re
import subprocess
import sys
from dataclasses import dataclass
from pathlib import Path

from capture import cli, errors_probe
from capture.csv_errors import FIELDS, FILES, N
from capture.csv_job import REQUIRES
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import (
    CAPTURES,
    CONTAINER,
    HERE,
    SHEET,
    TIME_LIMIT,
    Case,
    build,
    control_workbook,
    excel_version,
)

SUITE = "error_kinds"
WINDOWS = CAPTURES / "windows"
TYPES = range(0, 26)
KNOWN_SUBTYPES = {10: (-1,), 13: (3,)}
# errorType values past 25 and not numbers, each with subType 0, written as the text of an "i" key
ODD_TYPES = ["26", "27", "30", "100", "255", "256", "1000", "65535", "2147483648", "-1", "x", "",
             " 3", "3 ", "03", "3.0", "+3", "1e1"]  # fmt: skip
PLAIN = [*errors_probe.DEFINED, "#EXTERNAL!"]
COLUMNS = ["case", "outcome", "error", "A1 shown", "=A1 shown", "ERROR.TYPE(A1)", "ISERROR(A1)",
           "ERROR.TYPE(=A1)", "VALUETOTEXT(A1)", "A1 Value2"]  # fmt: skip
CONTROL = "control.xlsx"
Key = tuple[str, str, str]  # (name, type, value)
PYTHON_KEYS: tuple[Key, ...] = (
    ("correlationId", "s", ""), ("errorMessage", "s", ""), ("errorName", "s", ""),
    ("errorType", "i", "18"), ("subType", "i", "1"),
)  # fmt: skip


def fill(wb: object) -> None:
    ws = wb.active  # type: ignore[attr-defined]
    ws["A1"] = 1
    ws["B1"] = "=A1"
    ws["C1"] = "=ERROR.TYPE(A1)"
    ws["D1"] = "=ISERROR(A1)"
    ws["E1"] = "=_xlfn.VALUETOTEXT(A1)"
    ws["F1"] = "=ERROR.TYPE(B1)"
    for col in "ABCDEF":
        ws.column_dimensions[col].width = 30


def _rich(name: str, keys: tuple[Key, ...]) -> Case:
    rich = next(c for c in errors_probe.cases() if c.name == "rich 13")
    names = "".join(f'<k n="{k}" t="{t}"/>' for k, t, _ in keys)
    values = "".join(f"<v>{v}</v>" if v else "<v/>" for _, _, v in keys)
    parts = dict(rich.parts)
    parts["xl/richData/rdrichvaluestructure.xml"] = errors_probe.STRUCTURES.replace(
        '<k n="errorType" t="i"/><k n="subType" t="i"/>', names
    )
    parts["xl/richData/rdrichvalue.xml"] = errors_probe.VALUES.replace("<v>{n}</v><v>0</v>", values)
    return Case(name, rich.edits, parts)


def xlsx_cases() -> list[Case]:
    out = [Case("control")]
    for n in TYPES:
        for s in (0, 1, *KNOWN_SUBTYPES.get(n, ())):
            out.append(_rich(f"rich {n} sub {s}", (("errorType", "i", str(n)),
                                                     ("subType", "i", str(s)))))  # fmt: skip
    out.append(_rich("rich 11 without subType", (("errorType", "i", "11"),)))
    out.append(_rich("rich 18 sub 1, #PYTHON! keys", PYTHON_KEYS))
    for v in ODD_TYPES:
        out.append(_rich(f"rich errorType {v!r} sub 0", (("errorType", "i", v),
                                                          ("subType", "i", "0"))))  # fmt: skip
    a1 = errors_probe.A1
    for code in PLAIN:
        out.append(Case(f"plain {code}", ((SHEET, a1, f'<c r="A1" t="e"><v>{code}</v></c>'),)))
    return out


@dataclass(frozen=True)
class Files:
    xlsx: dict[str, tuple[str, bytes]]  # case -> (file name, bytes)
    csv: dict[str, tuple[str, bytes]]  # csv_errors' case -> (file name, bytes)


def files() -> Files:
    control = control_workbook(fill)
    xlsx = {c.name: (f"case{k:02d}.xlsx", build(control, c)) for k, c in enumerate(xlsx_cases())}
    return Files(xlsx, dict(FILES))


def manifest(job_id: str) -> dict[str, object]:
    fs = files()
    workbooks: list[dict[str, object]] = [
        {"file": name, "steps": [{"op": "open"},
                                 {"op": "read", "range": "A1:F1", "props": ["text", "value2"]}]}
        for name, _ in fs.xlsx.values()
    ]  # fmt: skip
    formulas = [[f"=ERROR.TYPE(A{r})", f"=ISERROR(A{r})", f"=A{r}", f"=ERROR.TYPE(D{r})"]
                for r in range(1, N + 1)]  # fmt: skip
    for name, _ in fs.csv.values():
        workbooks.append({"file": name, "steps": [
            {"op": "open"},
            {"op": "set_size", "columns": "A:E", "width": 30},
            {"op": "read", "range": f"A1:A{N}", "props": ["text", "value2"]},
            {"op": "write", "range": f"B1:E{N}", "formulas": formulas},
            {"op": "calculate", "kind": "full"},
            {"op": "read", "range": f"B1:E{N}", "props": ["text"]},
        ]})  # fmt: skip
    return {
        "schema": 1,
        "job_id": job_id,
        "package": "xlio",
        "purpose": "error_kinds: open workbooks holding every form of error a file can give a "
        "cell, and CSV files of error codes; read each error's text, ERROR.TYPE and Value2 "
        "while open",
        "requires": REQUIRES,
        "limits": {"job_seconds": 3600, "step_seconds": 300},
        "on_refused_open": "record",
        "control": CONTROL,
        "audit": False,
        "workbooks": workbooks,
    }


def write(job_id: str, out: Path) -> Path:
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    (folder / "job.json").write_text(json.dumps(manifest(job_id), indent=2) + "\n")
    (folder / "files" / CONTROL).write_bytes(control_workbook(fill))
    fs = files()
    for name, data in [*fs.xlsx.values(), *fs.csv.values()]:
        (folder / "files" / name).write_bytes(data)
    return folder


def _value2(v: dict[str, object]) -> str:
    if v.get("t") == "error":
        code = int(v.get("int", 0)) & 0xFFFF  # type: ignore[call-overload]
        return f"error {code}"
    if v.get("t") == "number":
        return f"number:{v.get('repr')}"
    return f"{v.get('t')}:{v.get('v', '')}"


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _blank(case: str, error: str) -> str:
    return "\t".join([case, "refused", error, *[""] * (len(COLUMNS) - 3)])


def read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/error_kinds.tsv`` and its manifest, from a job and its result."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    if header["manifest_sha256"] != _sha256(job / "job.json"):
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    for name, entry in header["inputs"].items():
        if entry["sha256"] != _sha256(job / "files" / name):
            sys.exit(f"the result's input {name} is not this job's")
    fs = files()
    books = outcome["workbooks"]
    lines: list[str] = []
    for case, wb in zip(fs.xlsx, books[: len(fs.xlsx)], strict=True):
        steps = wb["steps"]
        if steps[0]["status"] != "ok":
            lines.append(_blank(case, str(steps[0].get("result") or steps[0]["status"])[:120]))
            continue
        text, value2 = steps[1]["result"]["text"][0], steps[1]["result"]["value2"][0]
        a, b, c, d, e, f = (str(x) for x in text)
        lines.append("\t".join([case, "opened", "", a, b, c, d, f, e, _value2(value2[0])]))
    for (file, _), wb in zip(fs.csv.items(), books[len(fs.xlsx) :], strict=True):
        steps = wb["steps"]
        if steps[0]["status"] != "ok":
            lines += [_blank(f"csv {file} {x}", "refused") for x in FIELDS]
            continue
        cells, after = steps[2]["result"], steps[5]["result"]["text"]
        for r, field in enumerate(FIELDS):
            shown, value2 = str(cells["text"][r][0]), _value2(cells["value2"][r][0])
            et, ie, ref, ref_et = (str(x) for x in after[r])
            lines.append("\t".join([f"csv {file} {field}", "opened", "", shown, ref, et, ie,
                                    ref_et, "-", value2]))  # fmt: skip
    text_header = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    head = [
        f"# suite: {SUITE}",
        "# generator: capture/error_kinds.py",
        f"# method: the job beside this file ({SUITE}.job.json) opens each workbook through the",
        "#   object model and reads A1:F1 (Text, Value2) while it is open; each .csv file is",
        "#   opened, its fields read (Text, Value2), formulas written beside them and read",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text_header.splitlines()),
        "\t".join(COLUMNS),
    ]
    WINDOWS.mkdir(exist_ok=True)
    out = WINDOWS / f"{SUITE}.tsv"
    write_capture(out, head + lines)
    (WINDOWS / f"{SUITE}.job.json").write_bytes((job / "job.json").read_bytes())
    return out


def _osascript(args: list[str]) -> tuple[str, str]:
    try:  # the time limit kills osascript, which waiting on Excel ignores a terminate signal
        result = subprocess.run(
            ["osascript", *args], capture_output=True, text=True, check=False,
            timeout=int(TIME_LIMIT),
        )  # fmt: skip
    except subprocess.TimeoutExpired:
        subprocess.run(
            ["osascript", str(HERE / "restore_alerts.applescript")], check=False, timeout=20
        )
        return "", "time limit"
    if result.returncode != 0:
        found = re.search(r"\((-?\d+)\)", result.stderr)
        said = re.search(r"error: (.*)", result.stderr)  # Excel's words, not the script's path
        message = " ".join((said.group(1) if said else "").split())[:120]
        return "", f"{found.group(1)} {message}" if found else message
    return result.stdout.rstrip("\n"), ""


def mac() -> Path:
    """The Mac twin: the same files opened in Excel for Mac, ``tests/captures/error_kinds.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    fs = files()
    reads = [f'string value of range "{r}1" of active sheet' for r in "ABCDFE"]
    lines: list[str] = []
    src = CONTAINER / "xlio_error_kinds.xlsx"
    try:
        for case, (_, data) in fs.xlsx.items():
            src.write_bytes(data)
            out, error = _osascript([str(HERE / "live_reads.applescript"), str(src), *reads])
            if error:
                lines.append(_blank(case, error))
            else:
                values = [v.partition(":")[2] for v in out.split("\t")]
                if len(values) != 6:
                    raise SystemExit(f"unexpected output from live_reads.applescript: {out!r}")
                lines.append("\t".join([case, "opened", "", *values, "-"]))
            print(lines[-1], flush=True)
    finally:
        src.unlink(missing_ok=True)
    for file, (name, data) in fs.csv.items():
        csv_src, copy = CONTAINER / name, CONTAINER / "xlio_error_kinds_copy.xlsx"
        try:
            csv_src.write_bytes(data)
            copy.unlink(missing_ok=True)
            out, error = _osascript([str(HERE / "csv_errors.applescript"), str(csv_src),
                                     str(copy), str(N), "reference"])  # fmt: skip
            rows = [line.split("\t") for line in out.split("\n")] if not error else []
            if not error and (len(rows) != N or any(len(r) != 6 for r in rows)):
                raise SystemExit(f"unexpected output from csv_errors.applescript: {out!r}")
            for k, field in enumerate(FIELDS):
                case = f"csv {file} {field}"
                if error:
                    lines.append(_blank(case, error))
                    continue
                shown, _cls, et, ie, ref, ref_et = rows[k]
                lines.append("\t".join([case, "opened", "", shown, ref, et, ie, ref_et, "-", "-"]))
        finally:
            csv_src.unlink(missing_ok=True)
            copy.unlink(missing_ok=True)
        print("\n".join(lines[-N:]), flush=True)
    head = [
        f"# suite: {SUITE} (capture/error_kinds.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each workbook opened with alerts off and "
        "A1:F1 read while open (live_reads.applescript, string values); each .csv file opened, "
        "its fields read and formulas written beside them (csv_errors.applescript, reference); "
        "Value2 is Windows' only (-)",
        "\t".join(COLUMNS),
    ]
    out = CAPTURES / f"{SUITE}.tsv"
    write_capture(out, head + lines)
    return out


def current() -> str:
    """What xlio reads for A1 (or the field) in each case."""
    import xlio

    out = []
    for case, (_, data) in files().xlsx.items():
        try:
            with xlio.open(io.BytesIO(data)) as wb:
                a1 = next(c for c in wb.sheets[0].cells() if (c.row, c.column) == (1, 1))
            out.append(f"{case}\t{a1.type}:{a1.value!r}")
        except xlio.PackageError as exc:
            out.append(f"{case}\trefused ({str(exc)[:60]})")
    for file, (_, data) in FILES.items():
        with xlio.read_csv(io.BytesIO(data)) as wb:
            cells = {c.row: c for c in wb.sheets[0].cells()}
        for r, field in enumerate(FIELDS, start=1):
            out.append(f"csv {file} {field}\t{cells[r].type}:{cells[r].value!r}")
    return "\n".join(out)


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the Mac twin in Excel for Mac"),
        "current": (current, [], "print what xlio reads for each case (no Excel)"),
    })  # fmt: skip
