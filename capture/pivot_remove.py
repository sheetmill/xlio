"""What Excel writes when a pivot table's whole range is cleared (Home, Clear, Clear All).

    uv run python -m capture.pivot_remove write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_remove read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_remove mac                      # <suite>.tsv

Each case's base is a table Excel built for another capture (``CASES``): alone on its cache, with
page fields, with a second table on its cache or on another, with slicers and timelines of its own
or connected to another table too, with calculated items, with formats and merged labels, under a
validation, a link, a note and a conditional format (``dressed``). ``PT``'s
whole range, its page fields' rows included, is cleared, on Windows by the job's ``clear``, an
operation listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript (``clear range``), and an ``.xlsx`` copy saved. Recorded per case:
the names of the package's parts, those that relate or name the others whole, the pivot, slicer
and timeline parts, and the ``Pivot`` sheets' cells.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import (
    apply_job,
    cli,
    pivot_layout_options,
    pivot_shared,
    pivot_slicer_states,
    pivot_slicers,
    pivot_totals,
)
from capture.pivot_load import _one_line, anonymous

SUITE = "pivot_remove"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files"
# case: a file under tests/files, or the capture whose base it is and its case
CASES: dict[str, str] = {
    "alone": "pivot_refresh/basic.before",
    "pages": "pivot_pages/pages.before",
    "shared": "shared:",
    "apart": "pivot_slicers/two_caches.before",
    "slicer": "pivot_slicers/two_slicers.before",
    "slicer_chosen": "pivot_slicers/one.before",
    "slicer_page": "pivot_slicers/page_chosen.before",
    "slicer_copied": "pivot_slicers/copied.before",
    "slicer_shared": "states:both",
    "timeline": "pivot_slicers/timeline.before",
    "timeline_slicer": "pivot_slicers/timeline_own_slicer.before",
    "timeline_alone": "pivot_slicers/timeline_rows.before",
    "calculated": "pivot_calc_items/a_chain",
    "formatted": "pivot_formats/base",
    "merged": "layout:merge_tab",
    "dressed": "dressed:",
}


def _base(case: str) -> bytes:
    name = CASES[case]
    kind, colon, inner = name.partition(":")
    if kind == "dressed":
        return _dressed((FILES / "pivot_refresh" / "basic.before.xlsx").read_bytes())
    if kind == "shared":
        return pivot_shared.base()
    if kind == "states":
        return pivot_slicer_states.template(inner)
    if colon:
        return pivot_layout_options._base(inner)
    return (FILES / f"{name}.xlsx").read_bytes()


def _dressed(data: bytes) -> bytes:
    """A validation, a link, a note and a conditional format over cells in and below the table."""
    import xlio
    import xlio.edit
    from xlio import Hyperlink, Rule

    bold = xlio.DifferentialFormat(font=xlio.Font(bold=True))
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        sheet = package.sheet("Pivot")
        rule = xlio.DataValidation(type="whole", operator="between", formula1="1", formula2="9")
        sheet.add_data_validation([(4, 2, 12, 2)], rule)
        sheet.set_hyperlink(5, 1, 5, 1, Hyperlink(target="https://example.com/"))
        box = xlio.edit.NoteBox((3, 15, 0, 2, 5, 31, 4, 1), 1, 1, 108, 59)
        sheet.set_note(6, 2, "A note", author="user", box=box)
        sheet.add_conditional_format([(4, 2, 12, 2)], Rule("duplicateValues", dxf=bold))
        package.save_to(out)
    return out.getvalue()


def _whole(case: str) -> str:
    """The cleared range: the table's, its page fields' rows above it included."""
    import xlio

    with xlio.open(io.BytesIO(_base(case))) as book:
        table = next(t for t in book["Pivot"].pivot_tables if t.name == "PT")
        place = table.location
    first, _, last = place.ref.partition(":")
    letter, row = re.sub(r"\d", "", first), int(re.sub(r"\D", "", first))
    top = row - place.rows_per_page - 1 if place.rows_per_page else row
    return f"{letter}{top}:{last or first}"


def records(data: bytes) -> list[list[str]]:
    """The package's parts by name, those that name a pivot table, a cache or a slicer whole, and
    the pivot sheets' cells."""
    out = []
    with zipfile.ZipFile(io.BytesIO(anonymous(data))) as z:
        for name in sorted(z.namelist()):
            out.append(["name", name, ""])
            if re.search(r"\.rels$|workbook\.xml|Content_Types|worksheets/|drawings/", name):
                text = re.sub(r"<x15ac:absPath[^>]*/>", "", z.read(name).decode())
                out.append(["part", name, _one_line(text)])
    return out + pivot_slicers.records(data)


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {
        case: [{"op": "clear", "range": f"Pivot!{_whole(case)}", "what": "all"}] for case in CASES
    }


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook with a pivot table, clear its whole range and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_remove.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (a table Excel",
        "  built: capture/pivot_remove.py), clears all over the pivot table's whole range (clear)",
        "  and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_remove.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_remove.tsv``."""
    method = (
        "each case's base (a table Excel for Windows built: capture/pivot_remove.py) opened, the "
        "pivot table's whole range cleared through AppleScript (clear range), and an .xlsx copy "
        "saved"
    )

    def clear(case: str) -> str:
        return f'clear range range "{_whole(case)}" of worksheet "Pivot" of wb\n'

    return pivot_totals.mac_refreshes(
        SUITE,
        "capture/pivot_remove.py",
        list(CASES),
        _base,
        lambda _: None,
        method,
        records,
        body=clear,
    )


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
