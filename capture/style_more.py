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

The Windows job (``capture/apply_job.py``) makes the same changes through its ``format``
operation, and cases the Mac capture lacks: every class of rotation (which Excel for Mac refused
through AppleScript), the accounting underlines, a negative tint, theme colors on a fill and a
border, and palette and automatic colors (:data:`WINDOWS_CASES`), on the same file.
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

RED, YELLOW = 255, 65535  # r + 256 g + 65536 b
ACCENT1 = 5  # XlThemeColor: xlThemeColorAccent1, the file's theme 4
THIN = {"line_style": 1, "weight": 2}  # xlContinuous, xlThin


def _format(**fields: object) -> list[dict[str, object]]:
    return [{"op": "format", "range": "B2", **fields}]


WINDOWS_CASES: dict[str, list[dict[str, object]]] = {
    "base": [],
    "vertical top": _format(align={"vertical": -4160}),
    "diagonal up": _format(borders={"diagonal_up": THIN}),
    "diagonal both": _format(borders={"diagonal_up": THIN, "diagonal_down": THIN}),
    "rotation 0": _format(align={"orientation": 0}),
    "rotation up": _format(align={"orientation": 45}),
    "rotation down": _format(align={"orientation": -45}),
    "rotation 90": _format(align={"orientation": 90}),
    "rotation -90": _format(align={"orientation": -90}),
    "rotation 1": _format(align={"orientation": 1}),
    "rotation -1": _format(align={"orientation": -1}),
    "rotation 89": _format(align={"orientation": 89}),
    "rotation -89": _format(align={"orientation": -89}),
    "vertical text": _format(align={"orientation": -4166}),
    "font name": _format(font={"name": "Arial"}),
    "underline double": _format(font={"underline": -4119}),
    "underline single": _format(font={"underline": 2}),
    "underline single accounting": _format(font={"underline": 4}),
    "underline double accounting": _format(font={"underline": 5}),
    "strike": _format(font={"strikethrough": True}),
    "superscript": _format(font={"superscript": True}),
    "subscript": _format(font={"subscript": True}),
    "theme color": _format(font={"theme_color": ACCENT1}),
    "theme color tint": _format(font={"theme_color": ACCENT1, "tint": 0.4}),
    "theme color shade": _format(font={"theme_color": ACCENT1, "tint": -0.25}),
    "font palette": _format(font={"color_index": 3}),
    "font automatic": _format(font={"color_index": -4105}),
    "pattern": _format(interior={"pattern": 18}),
    "pattern colors": _format(interior={"color": YELLOW, "pattern_color": RED, "pattern": -4121}),
    "pattern automatic": _format(interior={"pattern": -4105}),
    "pattern color automatic": _format(interior={"pattern_color_index": -4105, "pattern": -4121}),
    "fill theme tint": _format(interior={"theme_color": ACCENT1, "tint": 0.6}),
    "fill palette": _format(interior={"color_index": 6}),
    "pattern color palette": _format(interior={"pattern_color_index": 3, "pattern": -4121}),
    "fill automatic": _format(interior={"color_index": -4105}),
    "pattern background automatic": _format(interior={"color_index": -4105, "pattern_color": RED,
                                                      "pattern": -4121}),
    "border color": _format(borders={"bottom": {**THIN, "color": RED}}),
    "border theme color": _format(borders={"bottom": {**THIN, "theme_color": ACCENT1,
                                                      "tint": -0.25}}),
    "border palette": _format(borders={"bottom": {**THIN, "color_index": 3}}),
    "border automatic": _format(borders={"bottom": {**THIN, "color_index": -4105}}),
    "shrink": _format(align={"shrink": True}),
    "indent": _format(align={"indent": 2}),
    "hidden": _format(formula_hidden=True),
}  # fmt: skip
"""The cases the job format's ``format`` reaches, the Mac's names where the Mac has the case:
every rotation class (Excel for Mac refused rotations through AppleScript), and palette and
automatic colors (``color_index``: palette 1 to 56, -4105 automatic). -4160 is xlTop, -4121
xlPatternDown, 18 xlPatternGray8."""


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
    purpose = (
        "style_more: open a workbook Excel saved, apply one format change (font, fill, "
        "border, alignment, rotation or protection) to a cell and save an .xlsx copy"
    )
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
