"""Which entries of a long font list Excel honours: the row each font's cell is fitted to.

    uv run python -m capture.font_cut write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.font_cut read JOB_DIR RESULT_DIR  # the Windows capture
    uv run python -m capture.font_cut mac                      # the Mac twin

Two workbooks, built from raw parts: ``styles.xml`` lists 1,100 fonts, font 0 Calibri 11 (the
default) and every other Arial 28, all alike in ``same`` and each a different color in
``distinct``; row ``r`` holds ``Wy`` on a cell format whose font is the ``r``-th of ``PROBES``,
and no row height is given, so Excel fits each row to its cell's font when it opens the file.
A font Excel honours gives a row about 35 points high; one it draws in the default font gives
the default row. Each row's height is read while the workbook is open,
with the font name the object model reports for the cell (Windows: ``read`` of ``row_height``
and ``read_format`` of ``font.name``; Mac: ``font_cut.applescript``).

The job format is sheetmill's, version 1:
https://github.com/sheetmill/sheetmill/blob/3adb865/docs/capture-jobs.md
"""

from __future__ import annotations

import datetime
import hashlib
import io
import json
import re
import subprocess
import sys
import zipfile
from pathlib import Path

from capture.csv_job import REQUIRES
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "font_cut"
WINDOWS = CAPTURES / "windows"
FONTS = 1_100
PROBES = [0, 1, 990, 997, 998, 999, 1000, 1001, 1050, 1099]
FILES = {"same": "font_cut_same.xlsx", "distinct": "font_cut_distinct.xlsx"}
COLUMNS = ["workbook", "row", "font", "outcome", "row height", "font name"]
_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PKG = "http://schemas.openxmlformats.org/package/2006/relationships"
_CT = "application/vnd.openxmlformats-officedocument.spreadsheetml"


def workbook(kind: str) -> bytes:
    """The workbook: 1,100 fonts, alike (``same``) or not (``distinct``), a row per probe."""
    fonts = ['<font><sz val="11"/><name val="Calibri"/></font>']
    fonts += [f'<font><sz val="28"/><color rgb="FF{k if kind == "distinct" else 0:06X}"/>'
              '<name val="Arial"/></font>' for k in range(1, FONTS)]  # fmt: skip
    xfs = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>']
    xfs += [f'<xf numFmtId="0" fontId="{f}" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
            for f in PROBES]  # fmt: skip
    styles = (
        f'<styleSheet xmlns="{_MAIN}"><fonts count="{FONTS}">{"".join(fonts)}</fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill>'
        '<fill><patternFill patternType="gray125"/></fill></fills>'
        '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'
        f'</cellStyleXfs><cellXfs count="{len(xfs)}">{"".join(xfs)}</cellXfs>'
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>'
        "</styleSheet>"
    )
    rows = "".join(
        f'<row r="{r}"><c r="A{r}" s="{r}" t="inlineStr"><is><t>Wy</t></is></c></row>'
        for r in range(1, len(PROBES) + 1)
    )
    parts = {
        "[Content_Types].xml": (
            '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">'
            '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.'
            'relationships+xml"/><Default Extension="xml" ContentType="application/xml"/>'
            f'<Override PartName="/xl/workbook.xml" ContentType="{_CT}.sheet.main+xml"/>'
            f'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="{_CT}.worksheet+xml"/>'
            f'<Override PartName="/xl/styles.xml" ContentType="{_CT}.styles+xml"/></Types>'
        ),
        "_rels/.rels": (
            f'<Relationships xmlns="{_PKG}"><Relationship Id="rId1" Type="{_REL}/officeDocument"'
            ' Target="xl/workbook.xml"/></Relationships>'
        ),
        "xl/workbook.xml": (
            f'<workbook xmlns="{_MAIN}" xmlns:r="{_REL}"><sheets>'
            '<sheet name="Data" sheetId="1" r:id="rId1"/></sheets></workbook>'
        ),
        "xl/_rels/workbook.xml.rels": (
            f'<Relationships xmlns="{_PKG}"><Relationship Id="rId1" Type="{_REL}/worksheet"'
            f' Target="worksheets/sheet1.xml"/><Relationship Id="rId2" Type="{_REL}/styles"'
            ' Target="styles.xml"/></Relationships>'
        ),
        "xl/worksheets/sheet1.xml": (
            f'<worksheet xmlns="{_MAIN}"><sheetData>{rows}</sheetData></worksheet>'
        ),
        "xl/styles.xml": styles,
    }
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for name, text in parts.items():
            z.writestr(zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0)), text)
    return out.getvalue()


def manifest(job_id: str) -> dict[str, object]:
    n = len(PROBES)
    return {
        "schema": 1,
        "job_id": job_id,
        "package": "xlio",
        "purpose": "font_cut: open a workbook of 1,100 fonts whose rows hold cells in fonts 0 to "
        "1,099; read each row's height Excel fits on opening, and the font name it reports",
        "requires": REQUIRES,
        "limits": {"job_seconds": 600, "step_seconds": 120},
        "on_refused_open": "record",
        "audit": False,
        "workbooks": [{"file": name, "steps": [
            {"op": "open"},
            {"op": "read", "range": f"A1:A{n}", "props": ["row_height"]},
            {"op": "read_format", "range": f"A1:A{n}", "props": ["font.name"]},
        ]} for name in FILES.values()],
    }  # fmt: skip


def write(job_id: str, out: Path) -> Path:
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    (folder / "job.json").write_text(json.dumps(manifest(job_id), indent=2) + "\n")
    for kind, name in FILES.items():
        (folder / "files" / name).write_bytes(workbook(kind))
    return folder


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/font_cut.tsv`` and its manifest, from a job and its result."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    if header["manifest_sha256"] != _sha256(job / "job.json"):
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    lines = []
    for kind, wb in zip(FILES, outcome["workbooks"], strict=True):
        steps = wb["steps"]
        if steps[0]["status"] != "ok":
            error = str(steps[0].get("result") or steps[0]["status"])[:200]
            lines.append("\t".join([kind, "-", "-", "refused", error, ""]))
            continue
        heights = steps[1]["result"]["row_height"]
        names = steps[2]["result"]["cells"]
        for r, font in enumerate(PROBES, start=1):
            h, name = heights[r - 1][0], names[r - 1][0]["font.name"]
            lines.append("\t".join([kind, str(r), str(font), "opened", repr(h), str(name)]))
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    head = [
        f"# suite: {SUITE}",
        "# generator: capture/font_cut.py",
        f"# method: the job beside this file ({SUITE}.job.json) opens the workbook through the",
        "#   object model and reads each row's height and the cell's Font.Name while it is open",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        "\t".join(COLUMNS),
    ]
    WINDOWS.mkdir(exist_ok=True)
    out = WINDOWS / f"{SUITE}.tsv"
    write_capture(out, head + lines)
    (WINDOWS / f"{SUITE}.job.json").write_bytes((job / "job.json").read_bytes())
    return out


def _open_on_the_mac(kind: str) -> list[str]:
    """The capture's lines for one workbook, opened in Excel for Mac."""
    src = CONTAINER / f"xlio_{FILES[kind]}"
    script = HERE / "font_cut.applescript"
    try:
        src.write_bytes(workbook(kind))
        try:  # the time limit kills osascript, which waiting on Excel ignores a terminate signal
            done = subprocess.run(["osascript", str(script), str(src), str(len(PROBES))],
                                  capture_output=True, text=True, check=False,
                                  timeout=int(TIME_LIMIT))  # fmt: skip
        except subprocess.TimeoutExpired:
            subprocess.run(["osascript", str(HERE / "restore_alerts.applescript")], check=False,
                           timeout=20)  # fmt: skip
            sys.exit("time limit")
    finally:
        src.unlink(missing_ok=True)
    if done.returncode != 0:
        found = re.search(r"error: (.*)", done.stderr)
        return ["\t".join([kind, "-", "-", "refused", (found.group(1) if found else "")[:160], ""])]
    got = [line.split("\t") for line in done.stdout.strip("\n").split("\n")]
    if len(got) != len(PROBES) or any(len(g) != 2 for g in got):
        sys.exit(f"unexpected output from font_cut.applescript: {done.stdout!r}")
    rows = enumerate(zip(PROBES, got, strict=True), start=1)
    return ["\t".join([kind, str(r), str(f), "opened", h, name]) for r, (f, (h, name)) in rows]


def mac() -> Path:
    """The Mac twin: ``tests/captures/font_cut.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    for kind in FILES:
        lines += _open_on_the_mac(kind)
    head = [
        f"# suite: {SUITE} (capture/font_cut.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: the workbook opened with alerts off "
        "(font_cut.applescript); each row's height and A's font name read while open, in each "
        "workbook",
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
