"""How Excel writes a format taken away, and a format set to its default: style_more's sequel.

    uv run python -m capture.style_remove write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.style_remove read JOB_DIR RESULT_DIR  # .../windows/style_remove.tsv

Each case opens a copy of ``tests/files/excel/style_base.xlsx`` (the base ``capture/style_apply.py``
had Excel save; not saved again here) in Excel for Windows through the job format's ``format``
and saves an ``.xlsx`` copy, recording what ``style_apply`` records: every record of
``styles.xml`` and the cells' ``s``. A removal (:data:`REMOVALS`) first sets a format on B2:B3,
then takes it away from B2 alone, so the format set stays in use by B3 and Excel keeps its
records at the save; a default (:data:`DEFAULTS`) sets a format's default value on B2, which has
none. One more case sets an automatic color behind a solid fill (its ``PatternColor``).
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, cli
from capture.style_apply import BASE, records

SUITE = "style_remove"
RED, YELLOW = 255, 65535  # r + 256 g + 65536 b


def _format(cells: str, **fields: object) -> dict[str, object]:
    return {"op": "format", "range": cells, **fields}


def _removal(set_: dict[str, object], remove: dict[str, object]) -> list[dict[str, object]]:
    return [_format("B2:B3", **set_), _format("B2", **remove)]


REMOVALS: dict[str, list[dict[str, object]]] = {
    "underline none": _removal({"font": {"underline": 2}}, {"font": {"underline": -4142}}),
    "baseline": _removal({"font": {"superscript": True}}, {"font": {"superscript": False}}),
    "bold off": _removal({"font": {"bold": True}}, {"font": {"bold": False}}),
    "italic off": _removal({"font": {"italic": True}}, {"font": {"italic": False}}),
    "strike off": _removal({"font": {"strikethrough": True}}, {"font": {"strikethrough": False}}),
    "wrap off": _removal({"align": {"wrap": True}}, {"align": {"wrap": False}}),
    "shrink off": _removal({"align": {"shrink": True}}, {"align": {"shrink": False}}),
    "hidden off": _removal({"formula_hidden": True}, {"formula_hidden": False}),
    "locked on": _removal({"locked": False}, {"locked": True}),
    "pattern none": _removal({"interior": {"color": YELLOW}}, {"interior": {"pattern": -4142}}),
    "rotation back": _removal({"align": {"orientation": 45}}, {"align": {"orientation": 0}}),
    "indent back": _removal({"align": {"indent": 2}}, {"align": {"indent": 0}}),
    "vertical back": _removal({"align": {"vertical": -4160}}, {"align": {"vertical": -4107}}),
    "horizontal back": _removal({"align": {"horizontal": -4108}}, {"align": {"horizontal": 1}}),
}  # fmt: skip
"""Removals: the format set on B2:B3, then taken away from B2 (-4107 is xlBottom, 1 xlGeneral)."""

DEFAULTS: dict[str, list[dict[str, object]]] = {
    "default wrap": [_format("B2", align={"wrap": False})],
    "default shrink": [_format("B2", align={"shrink": False})],
    "default indent": [_format("B2", align={"indent": 0})],
    "default vertical": [_format("B2", align={"vertical": -4107})],
    "default horizontal": [_format("B2", align={"horizontal": 1})],
    "default bold": [_format("B2", font={"bold": False})],
    "default underline": [_format("B2", font={"underline": -4142})],
    "default baseline": [_format("B2", font={"superscript": False})],
    "default locked": [_format("B2", locked=True)],
    "default hidden": [_format("B2", formula_hidden=False)],
}
"""Defaults: a format's default value set on B2, which has no format."""

CASES: dict[str, list[dict[str, object]]] = {
    "base": [],
    **REMOVALS,
    **DEFAULTS,
    "solid automatic background": [
        _format("B2", interior={"color": RED, "pattern_color_index": -4105, "pattern": 1})
    ],
}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("style_remove: open a workbook Excel saved, take a format away from a cell or set "
               "a format's default value, and save an .xlsx copy")  # fmt: skip
    return apply_job.write(job_id, out, purpose, CASES, BASE)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/style_remove.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of tests/files/excel/style_base.xlsx",
              "  per case through the object model, applies formats to B2 or B2:B3 (format) and",
              "  saves an .xlsx copy, read as capture/style_apply.py reads its saves"]  # fmt: skip
    return apply_job.read(SUITE, "capture/style_remove.py", method, job, result, CASES, records)


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
