"""Workbooks ``xlio.patch`` wrote errors into as rich values: does Excel open them, and as what?

    uv run python -m capture.rich_write write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.rich_write read JOB_DIR RESULT_DIR  # the Windows capture
    uv run python -m capture.rich_write mac                      # the Mac twin

Each case is a workbook ``xlio.patch`` wrote (at the commit this runs from), asking Excel to
recalculate on opening:

- ``fresh``: ``errors_probe``'s control, without rich values, given every pair ``patch`` writes
  as a rich value in A3:A15, each beside ``=ERROR.TYPE`` of it in B;
- ``handmade``: ``tests/files/excel/handmade.xlsx`` (Excel's, a picture in a cell: a rich value
  of its own), given ``#SPILL!`` in A40 beside ``=ERROR.TYPE(A40)``;
- ``error record``: ``errors_probe``'s ``rich 13`` (an ``_error`` record behind A1), given
  ``#FIELD!`` in A5 beside ``=ERROR.TYPE(A5)``;
- ``dynamic``: the control given a dynamic array ``=SEQUENCE(2)`` in G1 whose cached value is
  ``#SPILL!``, and ``#CALC!`` in A3 beside ``=ERROR.TYPE(A3)``.

Each case's cells are read while the workbook is open (text shown): a file Excel would repair
is refused (error -50 on the Mac, a refused open on Windows).
"""

from __future__ import annotations

import datetime
import hashlib
import json
import sys
import tempfile
from pathlib import Path

from capture import errors_probe
from capture.csv_job import REQUIRES
from capture.edition import edition_line
from capture.error_kinds import _osascript
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, build, control_workbook, excel_version

SUITE = "rich_write"
WINDOWS = CAPTURES / "windows"
COLUMNS = ["case", "cell", "outcome", "error", "shown"]


def pairs() -> list[object]:
    from xlio._richdata import RICH

    return list(RICH)


def _patched(data: bytes, cells: dict[tuple[int, int], object]) -> bytes:
    import xlio

    with tempfile.TemporaryDirectory() as folder:
        src, out = Path(folder) / "in.xlsx", Path(folder) / "out.xlsx"
        src.write_bytes(data)
        with xlio.open(src) as wb:
            sheet = wb.sheets[0].name
        xlio.patch(src, out, cells={sheet: cells})  # type: ignore[dict-item]
        return out.read_bytes()


def cases() -> dict[str, tuple[bytes, list[str]]]:
    """Case -> (the workbook, the cells to read)."""
    import xlio

    control = control_workbook(errors_probe.fill)
    fresh: dict[tuple[int, int], object] = {}
    for r, pair in enumerate(pairs(), start=3):
        fresh[r, 1] = xlio.CellEdit(None, pair)  # type: ignore[arg-type]
        fresh[r, 2] = xlio.CellEdit(f"ERROR.TYPE(A{r})", None)
    n = 2 + len(pairs())
    handmade = (HERE.parent / "tests" / "files" / "excel" / "handmade.xlsx").read_bytes()
    rich13 = build(control, next(c for c in errors_probe.cases() if c.name == "rich 13"))
    dynamic = {
        (1, 7): xlio.CellEdit("_xlfn.SEQUENCE(2)", xlio.ErrorCode.SPILL, "G1:G1", dynamic=True),
        (3, 1): xlio.CellEdit(None, xlio.ErrorCode.CALC),
        (3, 2): xlio.CellEdit("ERROR.TYPE(A3)", None),
    }
    return {
        "fresh": (_patched(control, fresh), [f"{c}{r}" for r in range(3, n + 1) for c in "AB"]),
        "handmade": (_patched(handmade, {(40, 1): xlio.CellEdit(None, xlio.ErrorCode.SPILL),
                                         (40, 2): xlio.CellEdit("ERROR.TYPE(A40)", None)}),
                     ["A40", "B40"]),
        "error record": (_patched(rich13, {(5, 1): xlio.CellEdit(None, xlio.ErrorCode.FIELD),
                                           (5, 2): xlio.CellEdit("ERROR.TYPE(A5)", None)}),
                         ["A1", "A5", "B5"]),
        "dynamic": (_patched(control, dynamic), ["G1", "G2", "A3", "B3"]),
    }  # fmt: skip


def manifest(job_id: str) -> dict[str, object]:
    workbooks = []
    for k, (_, refs) in enumerate(cases().values()):
        steps: list[dict[str, object]] = [{"op": "open"}]
        steps += [{"op": "read", "range": ref, "props": ["text"]} for ref in refs]
        workbooks.append({"file": f"case{k}.xlsx", "steps": steps})
    return {
        "schema": 1,
        "job_id": job_id,
        "package": "xlio",
        "purpose": "rich_write: open workbooks xlio wrote errors into as rich values; read the "
        "errors and ERROR.TYPE of each while open",
        "requires": REQUIRES,
        "limits": {"job_seconds": 1200, "step_seconds": 120},
        "on_refused_open": "record",
        "audit": False,
        "workbooks": workbooks,
    }


def write(job_id: str, out: Path) -> Path:
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    (folder / "job.json").write_text(json.dumps(manifest(job_id), indent=2) + "\n")
    for k, (data, _) in enumerate(cases().values()):
        (folder / "files" / f"case{k}.xlsx").write_bytes(data)
    return folder


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/rich_write.tsv`` and its manifest, from a job and its result."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    if header["manifest_sha256"] != _sha256(job / "job.json"):
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    lines = []
    for (case, (_, refs)), wb in zip(cases().items(), outcome["workbooks"], strict=True):
        steps = wb["steps"]
        if steps[0]["status"] != "ok":
            error = str(steps[0].get("result") or steps[0]["status"])[:200]
            lines += ["\t".join([case, ref, "refused", error, ""]) for ref in refs]
            continue
        for ref, step in zip(refs, steps[1:], strict=True):
            lines.append("\t".join([case, ref, "opened", "", str(step["result"]["text"][0][0])]))
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    head = [
        f"# suite: {SUITE}",
        "# generator: capture/rich_write.py",
        f"# method: the job beside this file ({SUITE}.job.json) opens each workbook through the",
        "#   object model and reads each listed cell's Text while it is open",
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
    """The Mac twin: ``tests/captures/rich_write.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    for k, (case, (data, refs)) in enumerate(cases().items()):
        src = CONTAINER / f"xlio_rich_write_{k}.xlsx"
        try:
            src.write_bytes(data)
            reads = [f'string value of range "{ref}" of active sheet' for ref in refs]
            out, error = _osascript([str(HERE / "live_reads.applescript"), str(src), *reads])
        finally:
            src.unlink(missing_ok=True)
        if error:
            lines += ["\t".join([case, ref, "refused", error, ""]) for ref in refs]
        else:
            shown = out.split("\t")
            if len(shown) != len(refs):
                sys.exit(f"unexpected output from live_reads.applescript: {out!r}")
            lines += [
                "\t".join([case, ref, "opened", "", s]) for ref, s in zip(refs, shown, strict=True)
            ]
        print(f"{case}: {'refused ' + error if error else 'opened'}", flush=True)
    head = [
        f"# suite: {SUITE} (capture/rich_write.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each workbook opened with alerts off and "
        "its listed cells read while open (live_reads.applescript, string values)",
        "\t".join(COLUMNS),
    ]
    out_path = CAPTURES / f"{SUITE}.tsv"
    write_capture(out_path, head + lines)
    return out_path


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
