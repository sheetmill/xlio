"""Does a blocked dynamic array that ``patch`` marked spill again once its way is cleared?

    uv run python -m capture.recalc_marks write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.recalc_marks read JOB_DIR RESULT_DIR  # the Windows capture
    uv run python -m capture.recalc_marks mac                      # the Mac twin

Two workbooks ``xlio.patch`` writes from ``errors_probe``'s control, without asking Excel to
recalculate on opening: H2 is a dynamic array ``=SEQUENCE(3)`` cached as ``#SPILL!``, H3 holds
``x`` in its way, and J2 is ``=H2``, cached as ``#SPILL!``. In ``marked``, H2 and J2 are given to
``recalculate=`` (H2 ``ca="1" aca="1"``, J2 ``ca="1"``); in ``unmarked`` they are not.
``plain marked`` and ``plain unmarked`` cache both as a plain ``#VALUE!`` instead, without a rich
value. Each is opened, H2:H4 and J2 read (text shown), H3 cleared, the cells read again, then
calculated (``Calculate``) and read a third time.
"""

from __future__ import annotations

import datetime
import hashlib
import json
import subprocess
import sys
import tempfile
from pathlib import Path

from capture import errors_probe
from capture.csv_job import REQUIRES
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, control_workbook, excel_version

SUITE = "recalc_marks"
WINDOWS = CAPTURES / "windows"
REFS = ["H2", "H3", "H4", "J2"]
PASSES = ["opened", "H3 cleared", "calculated"]
COLUMNS = ["case", "pass", "outcome", "error", *REFS]


def cases() -> dict[str, bytes]:
    import xlio

    control = control_workbook(errors_probe.fill)
    out = {}
    marked = {(2, 8), (2, 10)}
    for case, error, marks in (("marked", xlio.ErrorCode.SPILL, marked),
                               ("unmarked", xlio.ErrorCode.SPILL, set()),
                               ("plain marked", xlio.ErrorCode.VALUE, marked),
                               ("plain unmarked", xlio.ErrorCode.VALUE, set())):  # fmt: skip
        cells = {
            (2, 8): xlio.CellEdit("_xlfn.SEQUENCE(3)", error, "H2:H2", dynamic=True),
            (3, 8): xlio.CellEdit(None, "x"),
            (2, 10): xlio.CellEdit("H2", error),
        }
        with tempfile.TemporaryDirectory() as folder:
            src, dst = Path(folder) / "in.xlsx", Path(folder) / "out.xlsx"
            src.write_bytes(control)
            with xlio.open(src) as wb:
                sheet = wb.sheets[0].name
            xlio.patch(src, dst, cells={sheet: cells}, recalculate={sheet: marks},
                       full_calc_on_load=False)  # fmt: skip
            out[case] = dst.read_bytes()
    return out


def manifest(job_id: str) -> dict[str, object]:
    read = {"op": "read", "range": "H2:J4", "props": ["text"]}
    workbooks = [
        {"file": f"{case.replace(' ', '_')}.xlsx", "steps": [
            {"op": "open"}, read,
            {"op": "write", "range": "H3", "values": [[""]]}, read,
            {"op": "calculate", "kind": "normal"}, read,
        ]}
        for case in cases()
    ]  # fmt: skip
    return {
        "schema": 1,
        "job_id": job_id,
        "package": "xlio",
        "purpose": "recalc_marks: open workbooks whose blocked dynamic array xlio marked (or not) "
        "for recalculation; clear the cell in its way and read whether it spills",
        "requires": REQUIRES,
        "limits": {"job_seconds": 600, "step_seconds": 120},
        "on_refused_open": "record",
        "audit": False,
        "workbooks": workbooks,
    }


def write(job_id: str, out: Path) -> Path:
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    (folder / "job.json").write_text(json.dumps(manifest(job_id), indent=2) + "\n")
    for case, data in cases().items():
        (folder / "files" / f"{case.replace(' ', '_')}.xlsx").write_bytes(data)
    return folder


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/recalc_marks.tsv`` and its manifest, from a job and its result."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    if header["manifest_sha256"] != _sha256(job / "job.json"):
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    lines = []
    for case, wb in zip(cases(), outcome["workbooks"], strict=True):
        steps = wb["steps"]
        if steps[0]["status"] != "ok":
            error = str(steps[0].get("result") or steps[0]["status"])[:200]
            lines.append("\t".join([case, "-", "refused", error, *[""] * len(REFS)]))
            continue
        for name, step in zip(PASSES, (steps[1], steps[3], steps[5]), strict=True):
            grid = step["result"]["text"]  # rows 2 to 4, columns H to J
            got = [grid[0][0], grid[1][0], grid[2][0], grid[0][2]]
            lines.append("\t".join([case, name, "opened", "", *(str(g) for g in got)]))
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    head = [
        f"# suite: {SUITE}",
        "# generator: capture/recalc_marks.py",
        f"# method: the job beside this file ({SUITE}.job.json) opens each workbook through the",
        "#   object model, reads H2:J4's Text, writes H3 empty, reads, calculates, reads",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        "\t".join(COLUMNS),
    ]
    WINDOWS.mkdir(exist_ok=True)
    out = WINDOWS / f"{SUITE}.tsv"
    write_capture(out, head + lines)
    (WINDOWS / f"{SUITE}.job.json").write_bytes((job / "job.json").read_bytes())
    return out


def mac() -> Path:
    """The Mac twin: ``tests/captures/recalc_marks.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    for case, data in cases().items():
        src = CONTAINER / f"xlio_recalc_marks_{case.replace(' ', '_')}.xlsx"
        args = [str(HERE / "recalc_marks.applescript"), str(src), "H3", ",".join(REFS)]
        try:
            src.write_bytes(data)
            done = subprocess.run(["osascript", *args], capture_output=True, text=True,
                                  check=False, timeout=int(TIME_LIMIT))  # fmt: skip
        except subprocess.TimeoutExpired:
            subprocess.run(["osascript", str(HERE / "restore_alerts.applescript")], check=False,
                           timeout=20)  # fmt: skip
            sys.exit("time limit")
        finally:
            src.unlink(missing_ok=True)
        if done.returncode != 0:
            error = " ".join(done.stderr.split())[-160:]
            lines.append("\t".join([case, "-", "refused", error, *[""] * len(REFS)]))
            continue
        reads = [line.split("\t") for line in done.stdout.strip("\n").split("\n")]
        if len(reads) != 3 or any(len(r) != len(REFS) for r in reads):
            sys.exit(f"unexpected output from recalc_marks.applescript: {done.stdout!r}")
        lines += [
            "\t".join([case, name, "opened", "", *r]) for name, r in zip(PASSES, reads, strict=True)
        ]
        print(f"{case}: {reads}", flush=True)
    head = [
        f"# suite: {SUITE} (capture/recalc_marks.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each workbook opened with alerts off "
        "(recalc_marks.applescript), H2:H4 and J2 read (string values), H3 cleared, read, "
        "calculated, read",
        "\t".join(COLUMNS),
    ]
    out = CAPTURES / f"{SUITE}.tsv"
    write_capture(out, head + lines)
    return out


def main(argv: list[str]) -> None:
    if argv[:1] == ["write"] and len(argv) == 3:
        print(write(argv[1], Path(argv[2])))
    elif argv[:1] == ["read"] and len(argv) == 3:
        print(read(Path(argv[1]), Path(argv[2])))
    elif argv == ["mac"]:
        print(mac())
    else:
        raise SystemExit(__doc__)


if __name__ == "__main__":
    main(sys.argv[1:])
