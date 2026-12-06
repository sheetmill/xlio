"""Where Excel's Insert Picture dialog starts marking a picture for print, and re-encoding it.

    uv run python -m capture.picture_marks mac                      # captures/picture_marks.tsv
    uv run python -m capture.picture_marks write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.picture_marks read JOB_DIR RESULT_DIR  # windows/picture_marks.tsv

``picture_routes``' images (200 x 100 px of varied colors: a PNG with a ``pHYs`` chunk, a JPEG
with a JFIF density) at the resolutions that locate the thresholds ``picture_routes`` left open:
on the Mac, where marking starts (between 96 and 219 dpi) and where a marked JPEG starts being
re-encoded (between 220 and 300); on Windows, where marking starts (between 220 and 300). Each
inserted at B2 of ``picture_add``'s base by the dialog, as ``picture_routes`` inserts them, and
recorded as it records them.
"""

from __future__ import annotations

import datetime
import hashlib
import re
import subprocess
import tempfile
from pathlib import Path

from capture import apply_job, cli, picture_add, picture_dpi, picture_routes, picture_types
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "picture_marks"
COLUMNS = ["case", "kind", "index", "xml"]
MAC = [("png", d) for d in (120, 150, 180, 200, 210)] + [
    ("jfif", d) for d in (150, 200, 240, 260, 280)
]
WINDOWS = [("png", d) for d in (230, 240, 250, 260, 270, 280, 290)] + [
    ("jfif", d) for d in (240, 260, 280)
]


def _name(kind: str, dpi: int) -> str:
    return f"{kind}{dpi}.{'png' if kind == 'png' else 'jpg'}"


def images(folder: Path, cases: list[tuple[str, int]]) -> dict[str, Path]:
    """Each case's image, under its file name."""
    with tempfile.TemporaryDirectory() as tmp:
        src = Path(tmp) / "in.png"
        src.write_bytes(picture_routes._png(None))
        jpeg = picture_routes._sips(src, "jpeg", Path(tmp) / "out.jpg", 72)
    made = {}
    for kind, dpi in cases:
        data = picture_routes._png(dpi) if kind == "png" else picture_dpi.jpeg(jpeg, dpi, None)
        made[f"{kind} {dpi}"] = folder / _name(kind, dpi)
        made[f"{kind} {dpi}"].write_bytes(data)
    return made


def _step(case: str) -> dict[str, object]:
    kind, dpi = case.split()
    step = picture_routes._step("dialog png 96")
    keys = [{"input_path": _name(kind, int(dpi))} if isinstance(k, dict) and "input_path" in k
            else k for k in step["keys"]]  # type: ignore[attr-defined]  # fmt: skip
    return {**step, "keys": keys}


def _cases(which: list[tuple[str, int]]) -> list[str]:
    return [f"{k} {d}" for k, d in which]


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("picture_marks: open a workbook, insert a picture of a given resolution by the "
               "Insert Picture dialog (keystrokes) and save an .xlsx copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    base = out / "picture_marks_base.xlsx"
    picture_add._base(base)
    steps = {c: [_step(c)] for c in _cases(WINDOWS)}
    folder = apply_job.write(job_id, out, purpose, steps, base)
    images(folder / "files", WINDOWS)
    return folder


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/picture_marks.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of a base (built by",
              "  capture/picture_add.py) per case, inserts a picture made by",
              "  capture/picture_marks.py by the Insert Picture dialog (keystrokes) and saves",
              "  an .xlsx copy"]  # fmt: skip
    steps = {c: [_step(c)] for c in _cases(WINDOWS)}
    return apply_job.read(SUITE, "capture/picture_marks.py", method, job, result, steps,
                          picture_types.records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/picture_marks.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    made = images(CONTAINER, MAC)
    lines = []
    for name, path in made.items():
        data = path.read_bytes()
        lines.append(f"inputs\tmedia\t{name}\t{len(data)} {hashlib.sha256(data).hexdigest()}")
    try:
        for k, (case, path) in enumerate(made.items()):
            src, out = CONTAINER / f"xlio_mark_in{k}.xlsx", CONTAINER / f"xlio_mark_out{k}.xlsx"
            picture_add._base(src)
            out.unlink(missing_ok=True)
            try:
                run = subprocess.run(
                    ["osascript", str(HERE / "picture_add.applescript"), str(src), str(out), "ui",
                     "B2", str(path)],
                    capture_output=True, text=True, check=False, timeout=int(TIME_LIMIT),
                )  # fmt: skip
                if run.returncode != 0 or not out.exists():
                    said = re.search(r"error: (.*)", run.stderr)
                    error = _one_line(said[1] if said else run.stderr)[:300]
                    lines.append("\t".join([case, "refused", "", error]))
                else:
                    lines += [
                        "\t".join([case, *r]) for r in picture_types.records(out.read_bytes())
                    ]
            finally:
                src.unlink(missing_ok=True)
                out.unlink(missing_ok=True)
            print(case, flush=True)
    finally:
        for path in made.values():
            path.unlink(missing_ok=True)
    head = [
        f"# suite: {SUITE} (capture/picture_marks.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: images made by capture/picture_marks.py "
        "(and sips), each inserted by the Insert Picture dialog (System Events, "
        "picture_add.applescript) into picture_add's base, and the workbook saved",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
