"""Fixed-width text opened in Excel: the cells it makes from each column break and type.

    uv run python -m capture.fixed_width mac                      # tests/captures/fixed_width.tsv
    uv run python -m capture.fixed_width write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.fixed_width read JOB_DIR RESULT_DIR  # the Windows capture
    uv run python -m capture.fixed_width files                    # the cases, as they are written

Each case is a ``.txt`` file opened with ``open text file`` (``data type fixed width``, the
AppleScript form of ``Workbooks.OpenText`` with ``DataType:=xlFixedWidth``), given its column
breaks as ``field info``: each break's start position (0-based, in characters) and its column
type (``general``, ``text``, a date order such as ``DMY``, or ``skip``). Every cell of the rows
and columns the case can fill, and one column past them, is read while the workbook is open
(``fixed_width.applescript``): the text Excel shows, the class of its value, its formula and its
number format. The cases:

- ``general`` and ``text``: one field 12 characters wide, then a marker column, the field each
  of the forms a CSV field converts (numbers, percent, currency, leading zeros, ``TRUE``, an
  error code, ``=`` formulas, dates and times, fractions), under a General and a Text column;
- ``edges``: three fields 6 wide, with spaces at the edges and inside, a short line, an empty
  line and a line longer than the last break;
- ``skip``: a skipped column between two;
- ``dates``: one date under MDY, DMY and YMD columns;
- ``late start`` and ``unordered``: a first break past 0, and breaks out of order;
- ``utf-8 bom``, ``utf-8``, ``windows-1252``, ``mac roman``: characters of more than one byte
  around a break, so the position counts characters or bytes.
- ``tab`` and ``tab text``: tabs inside fields, under General and Text columns (a tab in the shown
  text is written ``\\t``, as the script escapes it);
- ``no breaks``: no ``field info`` given; ``past every line``: a break past every line's end;
  ``duplicate``: two breaks at one position, of two types; ``start row``: ``start row`` 3.

Each line ends with CR LF. A case Excel refuses records the error it gave. On Windows the job
opens each file with the job format's ``open_text`` (``Workbooks.OpenText``, the same breaks,
types and origin) and reads every cell's ``Text``, ``Value2``, ``Formula`` and ``NumberFormat``;
``utf-8 65001`` (origin code page 65001) runs only there, the Mac's ``open text file`` having no
such origin, and ``no breaks`` only on the Mac, the job format's ``open_text`` taking fixed width
only with breaks. ``files`` writes nothing to Excel's container.

The job format is sheetmill's, version 1:
https://github.com/sheetmill/sheetmill/blob/2aa0ec859c71790129d2a35764f50f8f05d35204/docs/capture-jobs.md
"""

from __future__ import annotations

import datetime
import hashlib
import json
import re
import subprocess
import sys
from dataclasses import dataclass
from pathlib import Path

from capture import cli
from capture.csv_job import REQUIRES
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, excel_version

SUITE = "fixed_width"
WINDOWS = CAPTURES / "windows"
TIME_LIMIT = 120  # seconds for one case: every cell is read on its own
COLUMNS = ["case", "outcome", "error", "row", "column", "shown", "class", "formula",
           "number format"]  # fmt: skip
CONVERSIONS = [
    "123", "-5", "1,234.5", "1e3", "50%", "$5", "(5)", "5-", "007", "0.10", "TRUE", "false",
    "#N/A", "=1+1", "=B1", "+1", "1/2/2024", "2024-01-02", "Jan 2", "1:30", "12:30 PM", "1/2",
    "1 1/2", "abc",
]  # fmt: skip
WIDE = ["日本語abc", "éabc", "a\U0001f600bc", "abcdef"]


@dataclass(frozen=True)
class Case:
    name: str
    lines: list[str]
    breaks: list[tuple[int, str]]  # (start position, type)
    encoding: str = "ascii"
    origin: str = ""  # "mac", "windows", "dos", or "" for none
    bom: bool = False
    start_row: int = 1
    windows_only: bool = False  # an origin only Windows takes (a code page number)

    def data(self) -> bytes:
        text = "".join(f"{line}\r\n" for line in self.lines)
        return (b"\xef\xbb\xbf" if self.bom else b"") + text.encode(self.encoding)

    def spec(self) -> str:
        return ",".join(f"{p}:{t}" for p, t in self.breaks)

    def size(self) -> tuple[int, int]:
        """The rows and columns to read: every field kept, and one column past them (four
        columns when no break is given)."""
        kept = sum(1 for _, t in self.breaks if t != "skip")
        return len(self.lines), kept + 1 if self.breaks else 4


def cases() -> list[Case]:
    marked = [f"{f:<12}x" for f in CONVERSIONS]
    return [
        Case("general", marked, [(0, "general"), (12, "general")]),
        Case("text", marked, [(0, "text"), (12, "general")]),
        Case(
            "edges",
            [
                "  ab  cd    ef  ",
                "ab    cd    ef",
                "   12   34  56 ",
                "a",
                "",
                "abcdefghijklmnopqrstu",
                "  1 2 x y z w ",
                "      x     x     x",
            ],
            [(0, "general"), (6, "general"), (12, "general")],
        ),
        Case(
            "skip", ["aaaabbbbcccc", "1   2   3   "], [(0, "general"), (4, "skip"), (8, "general")]
        ),
        Case(
            "dates",
            ["01/02/2024 01/02/2024 2024/01/02 x", "13/02/2024 13/02/2024 2024/13/02 x"],
            [(0, "MDY"), (11, "DMY"), (22, "YMD"), (33, "general")],
        ),
        Case("late start", ["abcdefghi", "123456789"], [(3, "general"), (6, "general")]),
        Case("unordered", ["abcdefghi", "123456789"], [(6, "general"), (0, "general")]),
        Case("utf-8 bom", WIDE, [(0, "general"), (2, "general")], "utf-8", "", True),
        Case("utf-8", WIDE, [(0, "general"), (2, "general")], "utf-8"),
        Case(
            "windows-1252",
            ["éabcd", "abcde"],
            [(0, "general"), (2, "general")],
            "cp1252",
            "windows",
        ),
        Case("mac roman", ["éabcd", "abcde"], [(0, "general"), (2, "general")], "mac_roman", "mac"),
        Case("tab", ["a\tbc   d", "ab\tcdef", "\t\tabcd"], [(0, "general"), (3, "general")]),
        Case("tab text", ["a\tbc   d", "ab\tcdef", "\t\tabcd"], [(0, "text"), (3, "text")]),
        Case("no breaks", ["abc def  ghi", "12  34  56", "1/2/2024  x", "  lead"], []),
        Case("past every line", ["abc", "abcdef"], [(0, "general"), (20, "general")]),
        Case(
            "duplicate",
            ["abcdefghi", "123456789"],
            [(0, "general"), (3, "general"), (3, "text"), (6, "general")],
        ),
        Case(
            "start row",
            ["skip1", "skip2", "abcdef", "123456"],
            [(0, "general"), (3, "general")],
            start_row=3,
        ),
        Case(
            "utf-8 65001",
            WIDE,
            [(0, "general"), (2, "general")],
            "utf-8",
            "65001",
            windows_only=True,
        ),
    ]


def _open_on_the_mac(case: Case, src: Path) -> tuple[list[list[str]], str]:
    """Excel for Mac's reads of each cell, or [] and the error Excel gave."""
    rows, cols = case.size()
    script = HERE / "fixed_width.applescript"
    args = [str(src), case.spec(), case.origin, str(rows), str(cols), str(case.start_row)]
    try:  # the time limit kills osascript, which waiting on Excel ignores a terminate signal
        result = subprocess.run(["osascript", str(script), *args], capture_output=True, text=True,
                                check=False, timeout=TIME_LIMIT)  # fmt: skip
    except subprocess.TimeoutExpired:
        subprocess.run(
            ["osascript", str(HERE / "restore_alerts.applescript")], check=False, timeout=20
        )
        return [], "time limit"
    if result.returncode != 0:
        found = re.search(r"\((-?\d+)\)", result.stderr)
        said = re.search(r"error: (.*)", result.stderr)  # Excel's words, not the script's path
        message = " ".join((said.group(1) if said else "").split())[:160]
        return [], f"{found.group(1)} {message}" if found else message
    cells = [line.split("\t") for line in result.stdout.strip("\n").split("\n")]
    if len(cells) != rows * cols or any(len(cell) != 6 for cell in cells):  # tabs are escaped
        raise SystemExit(f"unexpected output from fixed_width.applescript: {result.stdout!r}")
    return cells, ""


def mac() -> Path:
    """Every case opened in Excel for Mac: ``tests/captures/fixed_width.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    for k, case in enumerate(cases()):
        if case.windows_only:
            continue
        src = CONTAINER / f"xlio_fixed_width_{k:02d}.txt"
        try:
            src.write_bytes(case.data())
            cells, error = _open_on_the_mac(case, src)
        finally:
            src.unlink(missing_ok=True)
        if error:
            lines.append("\t".join([case.name, "refused", error, *[""] * 6]))
        else:
            lines += ["\t".join([case.name, "opened", "", *cell]) for cell in cells]
        print(f"{case.name}: {'refused ' + error if error else 'opened'}", flush=True)
    head = [
        f"# suite: {SUITE} (capture/fixed_width.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's .txt file opened with alerts "
        "off by open text file, data type fixed width, its field info (fixed_width.applescript); "
        "columns widened to 40; every cell read while open (string value, the class of the "
        "value, formula, number format)",
        "\t".join(COLUMNS),
    ]
    out = CAPTURES / f"{SUITE}.tsv"
    write_capture(out, head + lines)
    return out


def _letters(col: int) -> str:
    return "ABCDEFGHIJKLMNOPQRSTUVWXYZ"[col - 1]


def _escaped(s: str) -> str:
    """A backslash, tab, line feed and return written as the Mac's script writes them."""
    for raw, written in (("\\", "\\\\"), ("\t", "\\t"), ("\n", "\\n"), ("\r", "\\r")):
        s = s.replace(raw, written)
    return s


def job_cases() -> list[tuple[int, Case]]:
    """The cases the Windows job runs, with their numbers: every case given breaks (the job
    format's ``open_text`` takes fixed width only with its ``field_info``)."""
    return [(k, c) for k, c in enumerate(cases()) if c.breaks]


def manifest(job_id: str) -> dict[str, object]:
    workbooks: list[dict[str, object]] = []
    for k, case in job_cases():
        step: dict[str, object] = {"op": "open_text", "data_type": "fixed_width",
                                   "start_row": case.start_row}  # fmt: skip
        if case.breaks:
            step["field_info"] = [[p, ty] for p, ty in case.breaks]
        if case.origin:
            step["origin"] = int(case.origin) if case.origin.isdigit() else case.origin
        rows, cols = case.size()
        workbooks.append({"file": f"case{k:02d}.txt", "steps": [
            step,
            {"op": "read", "range": f"A1:{_letters(cols)}{rows}",
             "props": ["text", "value2", "formula", "number_format"]},
        ]})  # fmt: skip
    return {
        "schema": 1,
        "job_id": job_id,
        "package": "xlio",
        "purpose": "fixed_width: open text files as fixed-width text (open_text, OpenText with "
        "xlFixedWidth) with each case's breaks, types and origin; read every cell while open",
        "requires": REQUIRES,
        "limits": {"job_seconds": 1800, "step_seconds": 300},
        "on_refused_open": "record",
        "audit": False,
        "workbooks": workbooks,
    }


def write(job_id: str, out: Path) -> Path:
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    (folder / "job.json").write_text(json.dumps(manifest(job_id), indent=2) + "\n")
    for k, case in job_cases():
        (folder / "files" / f"case{k:02d}.txt").write_bytes(case.data())
    return folder


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def _value2(v: dict[str, object]) -> str:
    if v.get("t") == "error":
        return f"error {int(v.get('int', 0)) & 0xFFFF}"  # type: ignore[call-overload]
    if v.get("t") == "number":
        return f"number:{v.get('repr')}"
    return f"{v.get('t')}:{_escaped(str(v.get('v', '')))}"


WINDOWS_COLUMNS = ["case", "outcome", "error", "row", "column", "shown", "value2", "formula",
                   "number format"]  # fmt: skip


def read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/fixed_width.tsv`` and its manifest, from a job and its result."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    if header["manifest_sha256"] != _sha256(job / "job.json"):
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    lines = []
    for (_, case), wb in zip(job_cases(), outcome["workbooks"], strict=True):
        steps = wb["steps"]
        if steps[0]["status"] != "ok":
            error = str(steps[0].get("result") or steps[0]["status"])[:200]
            lines.append("\t".join([case.name, "refused", error, *[""] * 6]))
            continue
        got = steps[1]["result"]
        rows, cols = case.size()
        for r in range(rows):
            for c in range(cols):
                lines.append("\t".join([
                    case.name, "opened", "", str(r + 1), str(c + 1),
                    _escaped(str(got["text"][r][c])), _value2(got["value2"][r][c]),
                    _escaped(str(got["formula"][r][c])), str(got["number_format"][r][c]),
                ]))  # fmt: skip
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    head = [
        f"# suite: {SUITE}",
        "# generator: capture/fixed_width.py",
        f"# method: the job beside this file ({SUITE}.job.json) opens each text file as",
        "#   fixed-width text (open_text) and reads every cell's Text, Value2, Formula and",
        "#   NumberFormat while it is open; a backslash, tab, line feed or return is escaped",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        "\t".join(WINDOWS_COLUMNS),
    ]
    WINDOWS.mkdir(exist_ok=True)
    out = WINDOWS / f"{SUITE}.tsv"
    write_capture(out, head + lines)
    (WINDOWS / f"{SUITE}.job.json").write_bytes((job / "job.json").read_bytes())
    return out


def files() -> str:
    """The cases as written: name, breaks, origin, encoding, and each line's bytes."""
    out = []
    for case in cases():
        out.append(f"{case.name}\t{case.spec()}\torigin={case.origin or '-'}\t{case.encoding}"
                   f"{' with BOM' if case.bom else ''}\t{case.size()}")  # fmt: skip
        out += [f"\t{line.encode(case.encoding)!r}" for line in case.lines]
    return "\n".join(out)


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the Mac twin in Excel for Mac"),
        "files": (files, [], "print the cases as they are written (no Excel)"),
    })  # fmt: skip
