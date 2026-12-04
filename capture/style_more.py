"""How Excel writes the rest of the Format Cells dialog's changes: style_apply's second suite.

    uv run python -m capture.style_more mac                     # tests/captures/style_more.tsv
    uv run python -m capture.style_more write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.style_more read JOB_DIR RESULT_DIR  # .../windows/style_more.tsv

Each case (:data:`CASES`) opens a copy of ``tests/files/excel/style_base.xlsx`` (the base
``capture/style_apply.py`` had Excel save; not saved again here), applies a change to B2 through
AppleScript (``style_apply.applescript``) and saves it, recording what ``style_apply`` records:
every record of ``styles.xml`` and the cells' ``s``. The changes: a font name; double and single
underline; strikethrough; superscript and subscript; a theme color, and one with a tint; a
pattern, and a pattern with its color and the cell's color; a diagonal border, and both; a
bottom border with a color; top vertical alignment; shrink to fit; an indent; a rotation up and
down, and vertical text; a hidden formula.

The Windows job (``capture/apply_job.py``) makes the cases its ``format`` operation reaches
(:data:`WINDOWS_CASES`: vertical alignment and the diagonal borders) on the same file.
"""

from __future__ import annotations

import datetime
import re
import subprocess
from pathlib import Path

from capture import apply_job, cli
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version
from capture.style_apply import BASE, COLUMNS, records

SUITE = "style_more"
CELL = 'range "B2" of active sheet'
FONT = f"font object of {CELL}"
INTERIOR = f"interior object of {CELL}"


def _border(which: str) -> str:
    return f"(get border {CELL} which border {which})"


CASES: dict[str, list[str]] = {
    "base": [],
    "font name": [f'set name of {FONT} to "Arial"'],
    "underline double": [f"set underline of {FONT} to underline style double"],
    "underline single": [f"set underline of {FONT} to underline style single"],
    "strike": [f"set strikethrough of {FONT} to true"],
    "superscript": [f"set superscript of {FONT} to true"],
    "subscript": [f"set subscript of {FONT} to true"],
    "theme color": [f"set theme color of {FONT} to first accent theme color"],
    "theme color tint": [f"set theme color of {FONT} to first accent theme color",
                         f"set tint and shade of {FONT} to 0.4"],
    "pattern": [f"set pattern of {INTERIOR} to pattern gray 8"],
    "pattern colors": [f"set pattern of {INTERIOR} to pattern down",
                       f"set pattern color of {INTERIOR} to {{255, 0, 0}}",
                       f"set color of {INTERIOR} to {{255, 255, 0}}"],
    "diagonal up": [f"set weight of {_border('diagonal up')} to border weight thin"],
    "diagonal both": [f"set weight of {_border('diagonal up')} to border weight thin",
                      f"set weight of {_border('diagonal down')} to border weight thin"],
    "border color": [f"set weight of {_border('edge bottom')} to border weight thin",
                     f"set color of {_border('edge bottom')} to {{255, 0, 0}}"],
    "vertical top": [f"set vertical alignment of {CELL} to valign top"],
    "shrink": [f"set shrink to fit of {CELL} to true"],
    "indent": [f"set indent level of {CELL} to 2"],
    "rotation up": [f"set orientation of {CELL} to 45"],
    "rotation down": [f"set orientation of {CELL} to -45"],
    "vertical text": [f"set orientation of {CELL} to -4166"],
    "hidden": [f"set formula hidden of {CELL} to true"],
}  # fmt: skip

WINDOWS_CASES: dict[str, list[dict[str, object]]] = {
    "base": [],
    "vertical top": [{"op": "format", "range": "B2", "align": {"vertical": -4160}}],
    "diagonal up": [{"op": "format", "range": "B2",
                     "borders": {"diagonal_up": {"line_style": 1, "weight": 2}}}],
    "diagonal both": [{"op": "format", "range": "B2",
                       "borders": {"diagonal_up": {"line_style": 1, "weight": 2},
                                   "diagonal_down": {"line_style": 1, "weight": 2}}}],
}  # fmt: skip
"""The cases the job format's ``format`` reaches: top is -4160 (xlTop), a thin line weight 2."""


def mac() -> Path:
    """The Mac capture: ``tests/captures/style_more.tsv`` (the base is not saved again)."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, statements) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_more_in{k}.xlsx", CONTAINER / f"xlio_more_out{k}.xlsx"
        src.write_bytes(BASE.read_bytes())
        out.unlink(missing_ok=True)
        try:
            run = subprocess.run(
                ["osascript", str(HERE / "style_apply.applescript"), str(src), str(out),
                 *statements],
                capture_output=True, text=True, check=False, timeout=int(TIME_LIMIT),
            )  # fmt: skip
            if run.returncode != 0 or not out.exists():
                said = re.search(r"error: (.*)", run.stderr)
                lines.append("\t".join([case, "refused", "", (said[1] if said else "")[:200]]))
            else:
                lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
        finally:
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    head = [
        f"# suite: {SUITE} (capture/style_more.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: tests/files/excel/style_base.xlsx opened, "
        "each case's change applied to B2 through AppleScript (style_apply.applescript) and "
        "saved; the saved styles.xml's records as written, in order, and the cells' s",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("style_more: open a workbook Excel saved, apply a vertical alignment or diagonal "
               "borders to a cell and save an .xlsx copy")  # fmt: skip
    return apply_job.write(job_id, out, purpose, WINDOWS_CASES, BASE)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/style_more.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of tests/files/excel/style_base.xlsx",
              "  per case through the object model, applies formats to B2 (format) and saves an",
              "  .xlsx copy, read as the Mac capture is read"]  # fmt: skip
    return apply_job.read(SUITE, "capture/style_more.py", method, job, result, WINDOWS_CASES,
                          records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
