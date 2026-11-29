"""A sheet with two ``<ext>`` elements under the conditional-formatting extension's URI.

    uv run python -m capture.cf_ext_twice write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.cf_ext_twice read JOB_DIR RESULT_DIR  # the Windows capture
    uv run python -m capture.cf_ext_twice mac                      # the Mac twin

``errors_probe``'s control with an ``extLst`` added to its sheet: ``control`` holds one
``<ext>`` under ``{78C0D931-6437-407d-A8EE-F0AAD7539E65}`` with two ``x14`` expression rules
(on A1 and A2, each its own ``x14:dxf``); ``twice`` holds the same two rules, one in each of two
``<ext>`` elements under that URI; ``twice, second empty`` holds the control's ``<ext>`` and a
second one under the URI with an empty ``x14:conditionalFormattings``. Each workbook is opened
(a file Excel refuses or would repair records the error) and A1's text read while open.
"""

from __future__ import annotations

import datetime
import hashlib
import json
import sys
from pathlib import Path

from capture import errors_probe
from capture.csv_job import REQUIRES
from capture.edition import edition_line
from capture.error_kinds import _osascript
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import (
    CAPTURES,
    CONTAINER,
    HERE,
    SHEET,
    Case,
    build,
    control_workbook,
    excel_version,
)

SUITE = "cf_ext_twice"
WINDOWS = CAPTURES / "windows"
COLUMNS = ["case", "outcome", "error", "A1 shown"]
URI = "{78C0D931-6437-407d-A8EE-F0AAD7539E65}"
_X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
_XM = "http://schemas.microsoft.com/office/excel/2006/main"


def _format(n: int, ref: str) -> str:
    return (
        f'<x14:conditionalFormatting xmlns:xm="{_XM}"><x14:cfRule type="expression" '
        f'priority="{n}" id="{{00000000-0000-0000-0000-00000000000{n}}}"><xm:f>{ref}&gt;0</xm:f>'
        f"<x14:dxf><font><b/></font></x14:dxf></x14:cfRule><xm:sqref>{ref}</xm:sqref>"
        "</x14:conditionalFormatting>"
    )


def _ext(body: str) -> str:
    return f'<ext uri="{URI}" xmlns:x14="{_X14}"><x14:conditionalFormattings>{body}' + (
        "</x14:conditionalFormattings></ext>"
    )


EXT_LISTS = {
    "control": _ext(_format(1, "A1") + _format(2, "A2")),
    "twice": _ext(_format(1, "A1")) + _ext(_format(2, "A2")),
    "twice, second empty": _ext(_format(1, "A1") + _format(2, "A2")) + _ext(""),
}


def files() -> dict[str, bytes]:
    control = control_workbook(errors_probe.fill)
    return {
        case: build(control, Case(case, ((SHEET, "</worksheet>",
                                          f"<extLst>{ext}</extLst></worksheet>"),)))
        for case, ext in EXT_LISTS.items()
    }  # fmt: skip


def manifest(job_id: str) -> dict[str, object]:
    return {
        "schema": 1,
        "job_id": job_id,
        "package": "xlio",
        "purpose": "cf_ext_twice: open sheets holding the conditional-formatting extension's "
        "URI in one <ext> or in two; record a refusal, read A1 while open",
        "requires": REQUIRES,
        "limits": {"job_seconds": 600, "step_seconds": 120},
        "on_refused_open": "record",
        "audit": False,
        "workbooks": [
            {"file": f"case{k}.xlsx", "steps": [
                {"op": "open"}, {"op": "read", "range": "A1", "props": ["text"]}]}
            for k in range(len(EXT_LISTS))
        ],
    }  # fmt: skip


def write(job_id: str, out: Path) -> Path:
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    (folder / "job.json").write_text(json.dumps(manifest(job_id), indent=2) + "\n")
    for k, data in enumerate(files().values()):
        (folder / "files" / f"case{k}.xlsx").write_bytes(data)
    return folder


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/cf_ext_twice.tsv`` and its manifest, from a job and its result."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    if header["manifest_sha256"] != _sha256(job / "job.json"):
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    lines = []
    for case, wb in zip(EXT_LISTS, outcome["workbooks"], strict=True):
        steps = wb["steps"]
        if steps[0]["status"] != "ok":
            error = str(steps[0].get("result") or steps[0]["status"])[:200]
            lines.append("\t".join([case, "refused", error, ""]))
        else:
            lines.append("\t".join([case, "opened", "", str(steps[1]["result"]["text"][0][0])]))
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    head = [
        f"# suite: {SUITE}",
        "# generator: capture/cf_ext_twice.py",
        f"# method: the job beside this file ({SUITE}.job.json) opens each workbook through the",
        "#   object model and reads A1's Text while it is open",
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
    """The Mac twin: ``tests/captures/cf_ext_twice.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, data) in enumerate(files().items()):
        src = CONTAINER / f"xlio_cf_ext_twice_{k}.xlsx"
        try:
            src.write_bytes(data)
            reads = ['string value of range "A1" of active sheet']
            out, error = _osascript([str(HERE / "live_reads.applescript"), str(src), *reads])
        finally:
            src.unlink(missing_ok=True)
        lines.append(
            "\t".join([case, "refused" if error else "opened", error, "" if error else out])
        )
        print(lines[-1], flush=True)
    head = [
        f"# suite: {SUITE} (capture/cf_ext_twice.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each workbook opened with alerts off and A1 "
        "read while open (live_reads.applescript, string value); a refused open records Excel's "
        "error (-50 for a file Excel would repair)",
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
