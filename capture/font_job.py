"""Cell font sizes in fractions of a point, read through Excel for Windows' object model.

    uv run python -m capture.font_job write JOB_ID OUT_DIR [SUITE]     # the job folder
    uv run python -m capture.font_job read JOB_DIR RESULT_DIR [SUITE]  # the Windows capture
    uv run python -m capture.font_job current [SUITE]                  # what xlio reads

``SUITE`` is ``font_sizes`` (the default) or ``font_doubles``.

The ``edges`` capture's saved copies keep a cell font size cut to twentieths of a point (409.54
as 409.5); Excel for Mac's AppleScript gives a font size only as a whole number (capture
``live_reads``). This job opens ``edges``' workbook with its font's size rewritten (the sizes
``edges`` uses, and sizes between twentieths near 10 and 12) and reads A1's ``Font.Size`` while
the workbook is open (``read_format``), a number the object model gives with its fraction; the
saved copy's size is kept for the record.

``font_doubles``: sizes written as the 17 significant digits of a double that lies just below a
twentieth of a point (``10.199999999999999``, the double nearest 10.2, as a serializer of doubles
writes it), beside the short text of the same doubles (``10.2``), sizes whose 17-digit text is
above their twentieth (``10.050000000000001``), and texts of other doubles a little below 10.2
(``10.1999``, ``10.19999999999999``): whether Excel cuts the double it holds to twentieths, or
something closer to the decimal text.

The job format is sheetmill's, version 1:
https://github.com/sheetmill/sheetmill/blob/3adb865/docs/capture-jobs.md
"""

from __future__ import annotations

import hashlib
import io
import json
import re
import sys
import zipfile
from pathlib import Path

from capture import edges_probe
from capture.csv_job import REQUIRES
from capture.paths import write_capture
from capture.probe import CAPTURES, Case, build, control_workbook

WINDOWS = CAPTURES / "windows"
SIZES = (
    "10", "10.03", "10.05", "10.07", "11.11", "12", "12.3", "12.34", "12.35", "12.36", "12.4",
    "12.5", "12.6", "13", "409", "409.5", "409.51", "409.54", "409.55", "409.56", "409.6",
    "409.9", "410",
)  # fmt: skip
DOUBLES = (
    "1.1499999999999999", "2.2999999999999998", "4.5999999999999996", "8.1999999999999993",
    "9.1999999999999993", "10.199999999999999", "13.449999999999999", "16.399999999999999",
    "100.59999999999999", "409.44999999999999",
    "2.3", "10.2", "13.45", "409.45", "12.35", "11.1",
    "10.050000000000001", "12.300000000000001",
    "10.1999", "10.1999999999999", "10.19999999999999",
)  # fmt: skip
SUITES = {"font_sizes": SIZES, "font_doubles": DOUBLES}
PURPOSES = {
    "font_sizes": "font_sizes: open workbooks whose font has a fractional size, read A1's "
    "Font.Size while open, save an .xlsx copy",
    "font_doubles": "font_doubles: open workbooks whose font size is written as the text of a "
    "double just below or above a twentieth of a point, read A1's Font.Size while open, save "
    "an .xlsx copy",
}
CONTROL = "control.xlsx"
COLUMNS = ["case", "outcome", "error", "A1 Font.Size", "copy font 0 size"]


def _name(k: int) -> str:
    return f"size{k:02d}.xlsx"


def _saved(k: int) -> str:
    return f"size{k:02d}.saved.xlsx"


def files(suite: str = "font_sizes") -> dict[str, tuple[str, bytes]]:
    """Case -> (file name, bytes), in the job's order."""
    control = control_workbook(edges_probe.fill)
    out = {}
    for k, size in enumerate(SUITES[suite]):
        edit = (edges_probe.STYLES, edges_probe.SIZE, f'<sz val="{size}" />')
        out[f"font size {size}"] = (_name(k), build(control, Case("", (edit,))))
    return out


def manifest(job_id: str, suite: str = "font_sizes") -> dict[str, object]:
    workbooks = [
        {
            "file": name,
            "steps": [
                {"op": "open"},
                {"op": "read_format", "range": "A1", "props": ["font.size"]},
                {"op": "save_as", "name": _saved(k), "format": "xlsx"},
            ],
        }
        for k, (name, _) in enumerate(files(suite).values())
    ]
    return {
        "schema": 1,
        "job_id": job_id,
        "package": "xlio",
        "purpose": PURPOSES[suite],
        "requires": REQUIRES,
        "limits": {"job_seconds": 1800, "step_seconds": 300},
        "on_refused_open": "record",
        "control": CONTROL,
        "audit": False,
        "workbooks": workbooks,
    }


def write(job_id: str, out: Path, suite: str = "font_sizes") -> Path:
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    (folder / "job.json").write_text(json.dumps(manifest(job_id, suite), indent=2) + "\n")
    (folder / "files" / CONTROL).write_bytes(control_workbook(edges_probe.fill))
    for name, data in files(suite).values():
        (folder / "files" / name).write_bytes(data)
    return folder


def _copy_size(copy: Path) -> str:
    with zipfile.ZipFile(copy) as z:
        styles = z.read("xl/styles.xml").decode()
    font = re.search(r"<font>.*?</font>", styles, re.S)
    size = re.search(r'<sz val="([^"]*)"', font.group(0)) if font else None
    return size.group(1) if size else "-"


def _sha256(path: Path) -> str:
    return hashlib.sha256(path.read_bytes()).hexdigest()


def read(job: Path, result: Path, suite: str = "font_sizes") -> Path:
    """``tests/captures/windows/<suite>.tsv`` and its manifest, from a job and its result."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    header = outcome["header"]
    if header["manifest_sha256"] != _sha256(job / "job.json"):
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    for name, entry in header["inputs"].items():
        if entry["sha256"] != _sha256(job / "files" / name):
            sys.exit(f"the result's input {name} is not this job's")
    lines = []
    for k, (case, wb) in enumerate(zip(files(suite), outcome["workbooks"], strict=True)):
        steps = wb["steps"]
        if steps[0]["status"] != "ok":
            error = str(steps[0].get("result") or steps[0]["status"])[:200]
            lines.append("\t".join([case, "refused", error, "", ""]))
            continue
        size = steps[1]["result"]["cells"][0][0]["font.size"]
        copy = _copy_size(result / "artifacts" / _saved(k))
        lines.append("\t".join([case, "opened", "", repr(size), copy]))
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    head = [
        f"# suite: {suite}",
        "# generator: capture/font_job.py",
        f"# method: the job beside this file ({suite}.job.json) opens each workbook through the",
        "#   object model, reads A1's Font.Size while it is open (read_format) and saves an",
        "#   .xlsx copy, whose first font's size is read",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
        "\t".join(COLUMNS),
    ]
    WINDOWS.mkdir(exist_ok=True)
    out = WINDOWS / f"{suite}.tsv"
    write_capture(out, head + lines)
    (WINDOWS / f"{suite}.job.json").write_bytes((job / "job.json").read_bytes())
    return out


def current(suite: str = "font_sizes") -> str:
    """What xlio reads for A1's font size in each case."""
    import xlio

    out = []
    for case, (_, data) in files(suite).items():
        try:
            with xlio.open(io.BytesIO(data)) as wb:
                cell = next(c for c in wb.sheets[0].cells() if (c.row, c.column) == (1, 1))
                styles = wb.styles
                size = styles.fonts[styles.cell_formats[cell.style].font_id].size
            out.append(f"{case}\t{size!r}")
        except xlio.PackageError as exc:
            out.append(f"{case}\trefused: {exc}"[:160])
    return "\n".join(out)


def main(argv: list[str]) -> None:
    suite = argv[-1] if argv and argv[-1] in SUITES else "font_sizes"
    args = argv[:-1] if argv and argv[-1] in SUITES else argv
    if args[:1] == ["write"] and len(args) == 3:
        print(write(args[1], Path(args[2]), suite))
    elif args[:1] == ["read"] and len(args) == 3:
        print(read(Path(args[1]), Path(args[2]), suite))
    elif args == ["current"]:
        print(current(suite))
    else:
        sys.exit(__doc__)


if __name__ == "__main__":
    main(sys.argv[1:])
