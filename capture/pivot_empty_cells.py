"""What Excel writes in the cells of a pivot table that have no value, on every kind of line.

    uv run python -m capture.pivot_empty_cells write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_empty_cells read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_empty_cells mac                      # <suite>.tsv

Each case's base is table ``r1`` of capture ``pivot_options`` (``tests/files/pivot_options/``:
Region and Product on the rows, Year on the columns, Sum of Amount) or ``rc`` (Count of Amount
beside it), with "For empty cells show" as it comes (``plain``), off (``showMissing="0"``,
``zero``) or with a text (``missingCaption``, ``text``), and lines that hold no values: Region's
subtotals at the bottom (``bottom``) or none (``none``), a blank line after each region
(``blank``), the values field on the rows (``rows``), Region's and Year's subtotals by two
functions, which cross (``cross``), or Product's subtotals by two functions with East and West
hidden, which leaves D, a product, without records (``inner``). Each case is opened, its pivot
table refreshed (on Windows by the job's ``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case as
``capture/pivot_layout_options.py`` records it.
"""

from __future__ import annotations

import re
from pathlib import Path

from capture import apply_job, cli, pivot_mixed_forms, pivot_totals
from capture.pivot_forms_more import _changed, _values_on_rows
from capture.pivot_layout_options import records

SUITE = "pivot_empty_cells"
_SHOWN = {"plain": "", "zero": ' showMissing="0"', "text": ' missingCaption="-"'}
_LINES = {"bottom": ("r1", "cc"), "none": ("r1", "cc"), "blank": ("r1", "cc"),
          "rows": ("rc", "cc"), "rows_tab": ("rc", "tt"), "cross": ("r1", "cc"),
          "inner": ("r1", "cc"), "inner_tab": ("r1", "tt")}  # fmt: skip
# case: (the lines, what empty cells show)
CASES: dict[str, tuple[str, str]] = {
    f"{lines}_{shown}": (lines, shown) for lines in _LINES for shown in _SHOWN
}


def _functions(body: str) -> str:
    """A field's element with its subtotals by sum and by maximum."""
    body = body.replace("<pivotField ", '<pivotField sumSubtotal="1" maxSubtotal="1" ', 1)
    body = body.replace('<item t="default"/>', '<item t="sum"/><item t="max"/>')
    return re.sub(r'<items count="\d+"', f'<items count="{len(re.findall("<item ", body))}"', body)


def _base(case: str) -> bytes:
    lines, shown = CASES[case]
    base, forms = _LINES[lines]

    def change(xml: str) -> str:
        plain = tuple(o for o in ("bottom", "none") if o == lines)
        xml = pivot_mixed_forms._mixed(xml, forms, plain)
        wanted = {"cross": (0, 2), "inner": (1,), "inner_tab": (1,)}.get(lines, ())
        found = list(pivot_mixed_forms._FIELD.finditer(xml))
        for k in reversed(range(len(found))):
            body = found[k][0]
            if k in wanted:
                body = _functions(body)
            if k == 0 and lines == "blank":
                body = body.replace("<pivotField ", '<pivotField insertBlankRow="1" ', 1)
            if k == 0 and lines.startswith("inner"):  # East and West, shared items 0 and 1
                body = re.sub(r'<item x="([01])"/>', r'<item h="1" x="\1"/>', body)
            xml = xml[: found[k].start()] + body + xml[found[k].end() :]
        if lines.startswith("rows"):
            xml = _values_on_rows(xml, 2)
        return xml.replace(' name="PT"', f'{_SHOWN[shown]} name="PT"', 1)

    return _changed(pivot_mixed_forms._BASES[base].read_bytes(), change)


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [{"op": "refresh_pivot", "pivot": "PT"}] for case in CASES}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose pivot table has lines without values, refresh the pivot "
        "table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_empty_cells.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_empty_cells.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_empty_cells.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_empty_cells.tsv``."""
    method = (
        "each case's base (written by capture/pivot_empty_cells.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_empty_cells.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
