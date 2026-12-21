"""Windows jobs that open a copy of a base workbook per case, apply steps and save it.

The job format is sheetmill's, version 1:
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md

Each case is a workbook in the job: ``open``, the case's steps, ``save_as`` an ``.xlsx`` copy. The
result is read into ``tests/captures/windows/<suite>.tsv``, beside the job, with the columns of
the suite's Mac capture (``case``, ``kind``, ``index``, ``xml``): a case a step refused is one row
``refused`` with the error; otherwise the saved copy's records, as the Mac capture records them.
"""

from __future__ import annotations

import hashlib
import json
import sys
from collections.abc import Callable, Mapping, Sequence
from pathlib import Path

from capture import edges_probe
from capture.csv_job import REQUIRES
from capture.paths import write_capture
from capture.probe import CAPTURES, control_workbook

WINDOWS = CAPTURES / "windows"
CONTROL = "control.xlsx"
COLUMNS = ["case", "kind", "index", "xml"]
Steps = Mapping[str, Sequence[Mapping[str, object]]]


def _name(k: int) -> str:
    return f"case{k:02d}.xlsx"


def _saved(k: int) -> str:
    return f"case{k:02d}.saved.xlsx"


def manifest(job_id: str, purpose: str, cases: Steps, seconds: int = 1800) -> dict[str, object]:
    """The job: each case's workbook opened, its steps run, and saved as ``.xlsx``.

    ``seconds``: the job's time limit, where no person has a part in it.
    """
    workbooks = []
    for k, steps in enumerate(cases.values()):
        run = [{"op": "open"}, *steps, {"op": "save_as", "name": _saved(k), "format": "xlsx"}]
        workbooks.append({"file": _name(k), "steps": run})
    person = any(s.get("op") == "person" for steps in cases.values() for s in steps)
    return {
        "schema": 1,
        "job_id": job_id,
        "package": "xlio",
        "purpose": purpose,
        "requires": REQUIRES,
        **({"needs_person": True} if person else {}),
        "limits": (
            {"job_seconds": 3600, "step_seconds": 1800}
            if person  # a person's pace
            else {"job_seconds": seconds, "step_seconds": 300}
        ),
        "on_refused_open": "record",
        "control": CONTROL,
        "audit": False,
        "workbooks": workbooks,
    }


def write(
    job_id: str,
    out: Path,
    purpose: str,
    cases: Steps,
    base: Path | Mapping[str, Path],
    seconds: int = 1800,
) -> Path:
    """The job's folder: ``job.json`` and ``files/``, a copy of ``base`` per case.

    ``base`` may instead map each case to its own base workbook; ``seconds`` as in ``manifest``.
    """
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    (folder / "job.json").write_text(
        json.dumps(manifest(job_id, purpose, cases, seconds), indent=2) + "\n"
    )
    (folder / "files" / CONTROL).write_bytes(control_workbook(edges_probe.fill))
    for k, case in enumerate(cases):
        path = base if isinstance(base, Path) else base[case]
        (folder / "files" / _name(k)).write_bytes(path.read_bytes())
    return folder


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def read(
    suite: str,
    generator: str,
    method: Sequence[str],
    job: Path,
    result: Path,
    cases: Steps,
    records: Callable[[bytes], list[list[str]]],
    *,
    case_records: Callable[[str, bytes], list[list[str]]] | None = None,
    refusals: bool = False,
) -> Path:
    """``tests/captures/windows/<suite>.tsv`` and its job, from a job and its result.

    ``case_records``, if given, reads each saved copy instead of ``records``, told its case.
    ``refusals``: a job whose steps Excel refused is read too, each such case ``refused``.
    """
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok" and not (refusals and outcome.get("status") == "error"):
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    if header["manifest_sha256"] != _sha256(job / "job.json"):
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    for name, entry in header["inputs"].items():
        if entry["sha256"] != _sha256(job / "files" / name):
            sys.exit(f"the result's input {name} is not this job's")
    lines = []
    for k, (case, wb) in enumerate(zip(cases, outcome["workbooks"], strict=True)):
        failed = next((st for st in wb["steps"] if st["status"] != "ok"), None)
        if failed is not None:
            said = (failed.get("error") or {}).get("description") or (
                failed.get("error") or {}).get("message")  # fmt: skip
            error = str(failed.get("result") or said or failed["status"]).replace("\t", " ")[:200]
            lines.append("\t".join([case, "refused", "", error.replace("\n", " ")]))
            continue
        data = (result / "artifacts" / _saved(k)).read_bytes()
        rows = case_records(case, data) if case_records is not None else records(data)
        lines += ["\t".join([case, *r]) for r in rows]
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    head = [
        f"# suite: {suite}",
        f"# generator: {generator}",
        *("# " + line for line in method),
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        "\t".join(COLUMNS),
    ]
    WINDOWS.mkdir(exist_ok=True)
    out = WINDOWS / f"{suite}.tsv"
    write_capture(out, head + lines)
    (WINDOWS / f"{suite}.job.json").write_bytes((job / "job.json").read_bytes())
    return out
