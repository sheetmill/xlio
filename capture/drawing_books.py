"""Workbooks holding charts and drawings, opened by Excel for each case, changed and saved.

The shared half of ``chart_change``, ``chart_copy``, ``chart_data_rule``, ``chart_defaults`` and
``drawing_cut``, whose recordings are in ``tests/captures/drawings/`` and whose workbooks are in
``tests/files/drawings/``. On Windows a job in sheetmill's format (``capture/apply_job.py`` links
to it) opens a case's workbook, runs its steps and saves an ``.xlsx`` copy named after the case.
On the Mac a copy in Excel's container is opened, changed through AppleScript and saved in place. A
suite's ``rows`` reads each saved workbook into lines; a case whose workbook Excel did not save,
or one of whose statements it refused, is a line that says so. Nothing here drives Excel unless a
suite is told to.
"""

from __future__ import annotations

import datetime
import hashlib
import json
import shutil
import sys
from collections.abc import Callable, Mapping, Sequence
from pathlib import Path
from typing import Any

from capture import chart_template
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version

RECORDINGS = CAPTURES / "drawings"
FILES = CAPTURES.parent / "files" / "drawings"
Steps = Mapping[str, Sequence[Mapping[str, Any]]]
Rows = Callable[[str, Path], list[str]]


def workbooks(cases: Steps, files: Callable[[str], str], *, repair: bool = True) -> list[Any]:
    """A job's workbooks: each case's opened, its steps run, saved under its name and closed.

    ``files`` names a case's workbook; ``repair``: one Excel would repair is not told to fail.
    """
    opened = {"op": "open"} if repair else {"op": "open", "repair": "refuse"}
    return [
        {
            "file": files(case),
            "steps": [
                opened,
                *({**step, "id": f"{case}_{k}"} for k, step in enumerate(steps)),
                {"op": "save_as", "name": f"{case}.xlsx", "format": "xlsx"},
                {"op": "close", "save": False},
            ],
        }
        for case, steps in cases.items()
    ]


def write(job_id: str, out: Path, purpose: str, books: list[Any], files: Sequence[Path]) -> Path:
    """The Windows job's folder: ``job.json`` and ``files/``."""
    job = {"schema": 1, "job_id": job_id, "package": "xlio", "purpose": purpose,
           "requires": {"edition": "Microsoft 365"}, "workbooks": books}  # fmt: skip
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    (folder / "job.json").write_text(json.dumps(job, indent=1) + "\n", encoding="utf-8")
    for path in files:
        shutil.copy(path, folder / "files" / path.name)
    return folder


def read(
    suite: str, columns: str, cases: Sequence[str], rows: Rows, job: Path, result: Path,
    label: Callable[[str], str] = lambda case: "",
) -> Path:  # fmt: skip
    """``windows/<suite>.tsv`` and its job, from a job and its result."""
    manifest = (job / "job.json").read_bytes()
    said = json.loads((result / "result.json").read_text(encoding="utf-8"))
    said = said.get("header", said)
    if said["manifest_sha256"] != hashlib.sha256(manifest).hexdigest():
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    lines = [
        f"# capture/{suite}.py job {said['job_id']} (manifest_sha256 {said['manifest_sha256']}); "
        f"Excel {said['environment']['excel']['build']}",
        "# header (the job's result, copied whole):",
        *(
            "#   " + line
            for line in json.dumps(said, indent=1, sort_keys=True, ensure_ascii=False).splitlines()
        ),
        f"case\t{columns}",
    ]
    for case in cases:
        path = result / "artifacts" / f"{case}.xlsx"
        lines += [f"{case}\t{row}" for row in (
            rows(case, path) if path.exists() else [f"{label(case)}not saved\t"])]  # fmt: skip
    folder = RECORDINGS / "windows"
    folder.mkdir(parents=True, exist_ok=True)
    out = folder / f"{suite}.tsv"
    write_capture(out, lines)
    (folder / f"{suite}.job.json").write_bytes(manifest)
    return out


def tell(statement: str) -> None:
    """A statement to Excel for Mac."""
    chart_template._run(f'tell application "Microsoft Excel"\n{statement}\nend tell')


def mac(
    suite: str, columns: str, cases: Sequence[str], source: Callable[[str], bytes],
    change: Callable[[str], None], rows: Rows, method: str,
    label: Callable[[str], str] = lambda case: "",
) -> Path:  # fmt: skip
    """``<suite>_mac.tsv``: each case's workbook opened, changed, saved in place and read."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for case in cases:
        path = CONTAINER / f"xlio_{suite}_{case}.xlsx"
        path.write_bytes(source(case))
        refused = ""
        try:
            tell("set display alerts to false\nactivate\nopen workbook workbook file name "
                 f'"{path}" update links do not update links\ndelay 1')  # fmt: skip
            try:
                change(case)
            except RuntimeError as e:
                refused = " ".join(str(e).split())[:200]
            tell("save active workbook")
            found = [f"{label(case)}refused\t1 {refused}"] if refused else rows(case, path)
        except RuntimeError as e:
            found = [f"{label(case)}not saved\t{' '.join(str(e).split())[:200]}"]
        finally:
            chart_template._close(path)
            path.unlink(missing_ok=True)
        lines += [f"{case}\t{row}" for row in found]
        print(case, flush=True)
    head = [f"# suite: {suite} (capture/{suite}.py mac); Excel {excel_version()} for Mac, en_US",
            edition_line(),
            f"# captured: {datetime.date.today()}; method: {method}",
            f"case\t{columns}"]  # fmt: skip
    out = RECORDINGS / f"{suite}_mac.tsv"
    write_capture(out, head + lines)
    return out
