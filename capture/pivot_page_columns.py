"""What Excel writes refreshing pivot tables whose page fields are laid across columns.

    uv run python -m capture.pivot_page_columns write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_page_columns read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_page_columns mac                      # <suite>.tsv

Each case's base is the table of ``tests/files/pivot_options/r1.xlsx`` (Region and Product on the
rows, Year on the columns, Sum of Amount) with two or three of its fields on the page axis,
``pageWrap`` and ``pageOverThenDown`` as the PivotTable Options dialog writes "Report filter
fields per column" (or per row) and "Over, then down", one item chosen in the ``chosen`` cases,
and the table moved to ``A30``. Each case is opened, its pivot table refreshed (on
Windows by the job's ``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case:
the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them, each
cell's format resolved (``capture.pivot_formats``).
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_formats, pivot_options, pivot_refresh, pivot_totals
from capture.pivot_values_rows import _to_page

SUITE = "pivot_page_columns"
# case: (page fields, over then down, the fields per column or row, an item chosen)
CASES: dict[str, tuple[int, bool, int, bool]] = {
    **{f"three_{'over' if over else 'down'}_{wrap}": (3, over, wrap, False)
       for over in (False, True) for wrap in range(4)},
    **{f"two_{'over' if over else 'down'}_1": (2, over, 1, False) for over in (False, True)},
    "chosen_down_2": (3, False, 2, True),
    "chosen_over_2": (3, True, 2, True),
}  # fmt: skip


def _paged(xml: str, pages: int, over: bool, wrap: int) -> str:
    """Year, then the row fields, on the page axis, its order set, the table at ``A30``."""
    xml = _to_page(xml, 2)
    fields = [2, 0, 1][:pages]
    xml = xml.replace('axis="axisRow"', 'axis="axisPage"', pages - 1)
    left = [f for f in (0, 1) if f not in fields]
    rows = "".join(f'<field x="{f}"/>' for f in left)
    rows = f'<rowFields count="{len(left)}">{rows}</rowFields>' if left else ""
    xml = re.sub(r"<rowFields\b.*?</rowFields>", rows, xml, count=1, flags=re.S)
    body = "".join(f'<pageField fld="{f}" hier="-1"/>' for f in fields)
    xml = re.sub(r"<pageFields\b.*?</pageFields>",
                 f'<pageFields count="{pages}">{body}</pageFields>', xml, flags=re.S)  # fmt: skip
    order = (f' pageWrap="{wrap}"' if wrap else "") + (' pageOverThenDown="1"' if over else "")
    xml = xml.replace(' name="PT"', f'{order} name="PT"', 1)
    line = wrap or pages
    other = -(-pages // line)
    xml = re.sub(r"<(rowItems|colItems)\b.*?</\1>", r'<\1 count="1"><i/></\1>', xml, flags=re.S)
    down, across = (other, min(line, pages)) if over and wrap else (min(line, pages), other)
    if over and not wrap:
        down, across = 1, pages
    return re.sub(r"<location\b[^>]*/>", '<location ref="A30:B35" firstHeaderRow="1" '
                  f'firstDataRow="1" firstDataCol="1" rowPageCount="{down}" '
                  f'colPageCount="{across}"/>', xml, count=1)  # fmt: skip


def _base(name: str) -> bytes:
    pages, over, wrap, chosen = CASES[name]
    out = io.BytesIO()
    with zipfile.ZipFile(pivot_options.FILES / "r1.xlsx") as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                xml = _paged(body.decode("utf-8"), pages, over, wrap)
                if chosen:
                    xml = xml.replace('<pageField fld="0" ', '<pageField fld="0" item="1" ')
                body = xml.encode("utf-8")
            dst.writestr(info, body)
    return out.getvalue()


def records(data: bytes) -> list[list[str]]:
    parts = [r for r in pivot_refresh.records(data) if r[0] != "cell"]
    return parts + pivot_formats.records(data)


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
        f"{SUITE}: open a workbook whose pivot table has its page fields laid across columns, "
        "refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_page_columns.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_page_columns.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_page_columns.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_page_columns.tsv``."""
    method = (
        "each case's base (written by capture/pivot_page_columns.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_page_columns.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
