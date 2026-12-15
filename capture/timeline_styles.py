"""How Excel writes a custom timeline style's elements: ``timeline_styles``.

    uv run python -m capture.timeline_styles write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.timeline_styles read JOB_DIR RESULT_DIR  # .../windows/<suite>.tsv
    uv run python -m capture.timeline_styles write-fonts JOB_ID OUT_DIR   # the second job
    uv run python -m capture.timeline_styles read-fonts JOB_DIR RESULT_DIR

Each case opens a copy of ``tests/files/excel/style_base.xlsx`` (Excel saved it), adds a custom
style through the job's ``add_table_style`` (``Workbook.TableStyles.Add``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md)
and saves the workbook: ``timeline``, shown as a timeline style, with each of the seven timeline
element kinds (:data:`TIMELINE`, in that order) given a fill, a font color and bold or not, and a
top and bottom border, each element's colors its own (:func:`color`); ``timeline_slicer``, shown
for both, with two slicer element kinds after them. Recorded per case: ``styles.xml``'s
``tableStyles`` and ``dxfs`` elements and each extension of its ``extLst`` (by ``uri``) as written.

The second suite, ``timeline_styles_fonts`` (:data:`FONTS`), gives one element a font alone
(bold, italic, a color): a timeline style's first element, and a slicer style's.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture.fixtures import strip

SUITE = "timeline_styles"
BASE = Path(__file__).resolve().parent.parent / "tests" / "files" / "excel" / "style_base.xlsx"
TIMELINE = (
    "timeline_selection_label",
    "timeline_time_level",
    "timeline_period_labels1",
    "timeline_period_labels2",
    "timeline_selected_time_block",
    "timeline_unselected_time_block",
    "timeline_selected_time_block_space",
)
SLICER = ("slicer_selected_item_with_data", "slicer_unselected_item_with_data")


def color(k: int, part: int) -> int:
    """Element ``k``'s color for ``part`` (0 fill, 1 font, 2 border), as ``r + 256 g + 65536 b``.

    Each a distinct RRGGBB: red ``0x10 + 0x20 k``, green the part's, blue ``0x30 + 0x10 k``.
    """
    red, green, blue = 0x10 + 0x20 * k, (0x40, 0x80, 0xC0)[part], 0x30 + 0x10 * k
    return red + 256 * green + 65536 * blue


def _element(kind: str, k: int) -> dict[str, object]:
    edge = {"line_style": 1, "color": color(k, 2)}
    return {
        "type": kind,
        "format": {
            "font": {"color": color(k, 1), "bold": k % 2 == 0},
            "interior": {"color": color(k, 0)},
            "borders": {"top": edge, "bottom": edge},
        },
    }


CASES: dict[str, list[dict[str, object]]] = {
    "timeline": [{
        "op": "add_table_style", "name": "Probe", "show_as": ["timeline"],
        "elements": [_element(kind, k) for k, kind in enumerate(TIMELINE)],
    }],
    "timeline_slicer": [{
        "op": "add_table_style", "name": "Probe", "show_as": ["timeline", "slicer"],
        "elements": [_element(kind, k) for k, kind in enumerate((*TIMELINE, *SLICER))],
    }],
}  # fmt: skip


_FONT = {"font": {"color": color(1, 1), "bold": True, "italic": True}}
FONTS: dict[str, list[dict[str, object]]] = {
    "timeline_font": [{
        "op": "add_table_style", "name": "Probe", "show_as": ["timeline"],
        "elements": [{"type": "timeline_selection_label", "format": _FONT}],
    }],
    "slicer_font": [{
        "op": "add_table_style", "name": "Probe", "show_as": ["slicer"],
        "elements": [{"type": "slicer_selected_item_with_data", "format": _FONT}],
    }],
}  # fmt: skip


def records(data: bytes) -> list[list[str]]:
    """(kind, index, xml): ``tableStyles``, ``dxfs``, and each ``extLst`` extension by uri."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        styles = z.read("xl/styles.xml").decode()
    out = []
    for name in ("tableStyles", "dxfs"):
        m = re.search(rf"<{name}\b[^>]*?/>|<{name}\b.*?</{name}>", styles, re.S)
        out.append([name, "", m[0] if m else "absent"])
    ext = re.search(r"<extLst>(.*)</extLst>\s*</styleSheet>", styles, re.S)
    for m in re.finditer(r'<ext\b[^>]*\buri="([^"]+)"[^>]*>.*?</ext>', ext[1] if ext else "", re.S):
        out.append(["ext", m[1], m[0]])
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = f"{SUITE}: open a workbook, add a custom timeline style, save an .xlsx copy"
    return apply_job.write(job_id, out, purpose, CASES, BASE)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/timeline_styles.tsv``, its job, and the first case as Excel
    saved it (``tests/files/excel/style_timeline_set.xlsx``, stripped)."""
    method = [
        "method: the job beside this file opens a copy of tests/files/excel/style_base.xlsx,",
        "  adds the case's custom style (add_table_style) and saves an .xlsx copy",
    ]
    kept = BASE.parent / "style_timeline_set.xlsx"
    kept.write_bytes(strip((result / "artifacts" / "case00.saved.xlsx").read_bytes()))
    return apply_job.read(SUITE, "capture/timeline_styles.py", method, job, result, CASES,
                          records, refusals=True)  # fmt: skip


def fonts_write(job_id: str, out: Path) -> Path:
    """The second Windows job's folder."""
    purpose = f"{SUITE}_fonts: open a workbook, add a custom style whose element sets a font alone"
    return apply_job.write(job_id, out, purpose, FONTS, BASE)


def fonts_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/timeline_styles_fonts.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of tests/files/excel/style_base.xlsx,",
        "  adds the case's custom style (add_table_style) and saves an .xlsx copy",
    ]
    return apply_job.read(f"{SUITE}_fonts", "capture/timeline_styles.py", method, job, result,
                          FONTS, records, refusals=True)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "write-fonts": (fonts_write, ["job_id", "out:path"], "write the second job's folder"),
        "read-fonts": (fonts_read, ["job:path", "result:path"], "read the second job's result"),
    })  # fmt: skip
