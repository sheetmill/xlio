"""The same workbook saved by Excel for Windows as ``.xlsx`` and as ``.xlsb``, in one session.

    uv run python -m capture.windows_twins write JOB_ID OUT_DIR    # the job folder, for Windows
    uv run python -m capture.windows_twins read JOB_DIR RESULT_DIR
        # tests/files/windows_twins.tar.xz, tests/captures/windows/windows_twins.tsv

The sources are those of ``capture/binary_twins.py`` (``binary_twins`` and ``binary_pivots``),
without the formulas and sheets Excel for Mac refused of them, and without what leads to another
workbook, which a job may not hold: ``linked``, and ``names``' ``[0]!`` formulas. The
job, in sheetmill's format,
version 1 (https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md,
whose ``save_as`` takes the format ``xlsb``), opens each source and saves it in both formats,
the ``.xlsx`` first, as ``capture/binary_twins.py`` does. Kept: both files, without what names a
person, a folder or a printer (``fixtures.strip``), and per source the outcome and each
file's SHA-256.
"""

from __future__ import annotations

import ast
import hashlib
import json
import sys
import tempfile
from collections.abc import Callable
from pathlib import Path

from capture import archives, cli, edges_probe, twin_pivots
from capture.apply_job import CONTROL, REQUIRES, WINDOWS
from capture.binary_twins import CAPTURES, LISTED, PIVOT_SUITE, SOURCES, SUITE
from capture.fixtures import strip
from capture.paths import write_capture
from capture.probe import control_workbook

NAME = "windows_twins"
FILES = CAPTURES.parent / "files" / NAME
KINDS = ("xlsx", "xlsb")
NOT_SENT = ("linked",)


def _refused(suite: str) -> dict[str, list[str]]:
    """What Excel for Mac refused of each source, as the capture ``suite`` records it."""
    out: dict[str, list[str]] = {}
    for line in (CAPTURES / f"{suite}.tsv").read_text(encoding="utf-8").splitlines():
        fields = line.split("\t")
        if len(fields) == 4 and fields[1] == "refused":
            out.setdefault(fields[0], []).append(ast.literal_eval(fields[3]))
    return out


def sources() -> dict[str, Callable[[Path], None]]:
    """What builds each source, by its name."""
    out: dict[str, Callable[[Path], None]] = {}
    for suite, makes, listed in (
        (SUITE, SOURCES, LISTED), (PIVOT_SUITE, twin_pivots.SOURCES, twin_pivots.LISTED),
    ):  # fmt: skip
        refused = _refused(suite)
        for name, make in makes.items():
            if name in NOT_SENT:
                continue
            left = refused.get(name, []) + (
                [x for x in listed[name][1] if "[0]!" in x] if name in listed else []
            )
            if left:
                by_list, items = listed[name]
                kept = [x for x in items if x not in left]
                out[name] = lambda path, by=by_list, held=kept: by(path, held)  # type: ignore[misc]
            else:
                out[name] = make
    return out


def _saved(name: str, kind: str) -> str:
    return f"{name}.saved.{kind}"


def manifest(job_id: str, names: list[str]) -> dict[str, object]:
    return {
        "schema": 1,
        "job_id": job_id,
        "package": "xlio",
        "purpose": f"{NAME}: open each workbook and save it as {' and as '.join(KINDS)}",
        "requires": REQUIRES,
        "limits": {"job_seconds": 3600, "step_seconds": 300},
        "on_refused_open": "record",
        "control": CONTROL,
        "audit": False,
        "workbooks": [
            {"file": f"{name}.xlsx", "steps": [{"op": "open"}, *(
                {"op": "save_as", "name": _saved(name, kind), "format": kind} for kind in KINDS)]}
            for name in names
        ],
    }  # fmt: skip


def write(job_id: str, out: Path) -> Path:
    """The job's folder."""
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    makes = sources()
    (folder / "job.json").write_text(json.dumps(manifest(job_id, list(makes)), indent=2) + "\n")
    (folder / "files" / CONTROL).write_bytes(control_workbook(edges_probe.fill))
    for name, make in makes.items():
        make(folder / "files" / f"{name}.xlsx")
    return folder


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def read(job: Path, result: Path) -> Path:
    """The archive of both files of each source, and the capture beside the job."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") not in ("ok", "error"):
        sys.exit(f"the job did not end: {outcome.get('status')!r}")
    header = outcome["header"]
    if header["manifest_sha256"] != _sha256(job / "job.json"):
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    for name, entry in header["inputs"].items():
        if entry["sha256"] != _sha256(job / "files" / name):
            sys.exit(f"the result's input {name} is not this job's")
    lines = []
    with tempfile.TemporaryDirectory() as scratch:
        folder = Path(scratch) / NAME
        folder.mkdir()
        for held in outcome["workbooks"]:
            name = held["file"].removesuffix(".xlsx")
            failed = next((s for s in held["steps"] if s["status"] != "ok"), None)
            if failed is not None:
                error = failed.get("error") or {}
                said = error.get("description") or error.get("message") or failed["status"]
                lines.append(f"{name}\toutcome\t\t{failed['op']}: {' '.join(str(said).split())}")
                continue
            lines.append(f"{name}\toutcome\t\tsaved")
            for kind in KINDS:
                try:
                    kept = archives.plain(
                        strip((result / "artifacts" / _saved(name, kind)).read_bytes())
                    )
                except SystemExit as left:  # a folder of the machine in it: not kept
                    lines.append(f"{name}\tleft out\t{name}.{kind}\t{left}")
                    continue
                (folder / f"{name}.{kind}").write_bytes(kept)
                digest = hashlib.sha256(kept).hexdigest()
                lines.append(f"{name}\tfile\t{name}.{kind}\t{digest}")
        archives.pack(folder).replace(FILES.with_name(NAME + archives.SUFFIX))
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    head = [
        f"# suite: {NAME}",
        "# generator: capture/windows_twins.py",
        f"# method: the job beside this file ({NAME}.job.json) opens each source and saves it in",
        "#   both formats; the parts of each copy are then stored uncompressed",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        "case\tkind\tfile\tvalue",
    ]
    out = WINDOWS / f"{NAME}.tsv"
    write_capture(out, head + lines)
    (WINDOWS / f"{NAME}.job.json").write_bytes((job / "job.json").read_bytes())
    return out


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (write, ["job_id", "out:path"], "write the job's folder, without Excel"),
        "read": (read, ["job:path", "result:path"], "write the capture from the job's result"),
    })  # fmt: skip
