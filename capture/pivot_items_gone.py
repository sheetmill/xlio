"""What Excel writes refreshing a pivot table that points at an item the refresh drops.

    uv run python -m capture.pivot_items_gone write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_items_gone read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_items_gone mac                      # <suite>.tsv

A field of dates alone drops the items no record has any more, one of numbers and texts the texts.
Each case's base is a table Excel for Windows built (``tests/files/pivot_items_gone``: Key, four
dates or two numbers and two texts, with Region, Item and Qty; made for
https://github.com/sheetmill/xlrecalc/blob/main/capture/pivot_gone_probe.py) changed in file form:
the page shown (``page_*``), the item a data field is shown relative to (``from_*``,
``percent_*``, ``running_*``) or the one another field is sorted at (``sort_*``) is one of Key's,
and the source's records of some of Key's items hold another's value. Then the table is refreshed:
on Windows by the job's ``refresh_pivot``, on the Mac through AppleScript. Recorded per case: the
pivot parts and the ``Pivot`` sheet's cells, as ``capture/pivot_refresh.py`` records them.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_refresh, pivot_totals

SUITE = "pivot_items_gone"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
_TABLE = "xl/pivotTables/pivotTable1.xml"
_SHEET = "xl/worksheets/sheet1.xml"
# case: (the table, what points at an item, the item's position, the items that leave)
CASES: dict[str, tuple[str, str, int, tuple[int, ...]]] = {
    "page_1_gone": ("page", "page", 1, (1,)),
    "page_0_gone": ("page", "page", 0, (0,)),
    "page_3_gone": ("page", "page", 3, (3,)),
    "page_2_before": ("page", "page", 2, (0,)),
    "page_1_two": ("page", "page", 1, (1, 2)),
    "page_mixed_3_gone": ("mpage", "page", 3, (3,)),
    "page_mixed_3_before": ("mpage", "page", 3, (2,)),
    "from_1_gone": ("rows", "difference", 1, (1,)),
    "from_0_gone": ("rows", "difference", 0, (0,)),
    "from_3_gone": ("rows", "difference", 3, (3,)),
    "from_2_before": ("rows", "difference", 2, (0,)),
    "from_next_gone": ("rows", "difference", 1048829, (1,)),
    "from_mixed_3_gone": ("mrows", "difference", 3, (3,)),
    "from_mixed_3_before": ("mrows", "difference", 3, (2,)),
    "percent_1_gone": ("rows", "percent", 1, (1,)),
    "percent_2_before": ("rows", "percent", 2, (0,)),
    "percent_from_1_gone": ("rows", "percentDiff", 1, (1,)),
    "running_gone": ("rows", "runTotal", 0, (1,)),
    "sort_1_gone": ("cols", "sort", 1, (1,)),
    "sort_0_gone": ("cols", "sort", 0, (0,)),
    "sort_3_gone": ("cols", "sort", 3, (3,)),
    "sort_2_before": ("cols", "sort", 2, (0,)),
    "sort_2_two": ("cols", "sort", 2, (0, 1)),
}


def _pointed(xml: str, what: str, at: int) -> str:
    if what == "page":
        return xml.replace('<pageField fld="0"', f'<pageField fld="0" item="{at}"')
    if what != "sort":
        return re.sub(r'(<dataField [^>]*?)baseField="0" baseItem="0"',
                      rf'\1showDataAs="{what}" baseField="0" baseItem="{at}"', xml)  # fmt: skip
    scope = (
        '<autoSortScope><pivotArea dataOnly="0" outline="0" fieldPosition="0"><references '
        'count="2"><reference field="4294967294" count="1" selected="0"><x v="0"/></reference>'
        f'<reference field="0" count="1" selected="0"><x v="{at}"/></reference></references>'
        "</pivotArea></autoSortScope>"
    )
    m = list(re.finditer(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", xml, re.S))[2]
    element = m[0].replace("<pivotField ", '<pivotField sortType="descending" ', 1)
    element = element.replace("</pivotField>", scope + "</pivotField>")
    return xml[: m.start()] + element + xml[m.end() :]


def _left(xml: str, gone: tuple[int, ...]) -> str:
    """Each item gone's records (four, in Key's order) given the value of the first item left."""
    kept = next(k for k in range(4) if k not in gone)
    cells = {int(m[1]): m for m in re.finditer(r'<c r="A(\d+)"([^>]*)>(.*?)</c>', xml, re.S)}
    body = cells[4 * kept + 2]
    for k in sorted(gone, reverse=True):
        for row in range(4 * k + 5, 4 * k + 1, -1):
            m = cells[row]
            xml = xml[: m.start()] + f'<c r="A{row}"{body[2]}>{body[3]}</c>' + xml[m.end() :]
    return xml


def _base(case: str) -> bytes:
    name, what, at, gone = CASES[case]
    out = io.BytesIO()
    with zipfile.ZipFile(FILES / f"{name}.xlsx") as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename == _TABLE:
                new = _pointed(body.decode("utf-8"), what, at).encode("utf-8")
                if new == body:
                    raise ValueError(f"{case}: nothing points at an item")
                body = new
            elif info.filename == _SHEET:
                body = _left(body.decode("utf-8"), gone).encode("utf-8")
            dst.writestr(info, body)
    return out.getvalue()


def records(data: bytes) -> list[list[str]]:
    return pivot_refresh.records(data)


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
        f"{SUITE}: open a workbook whose pivot table points at an item its source has lost, "
        "refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_items_gone.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_items_gone.py from a table Excel built), refreshes the pivot table",
        "  (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_items_gone.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_items_gone.tsv``."""
    method = (
        "each case's base (written by capture/pivot_items_gone.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(
        SUITE, "capture/pivot_items_gone.py", list(CASES), _base, lambda _: None, method,
        records, table='"PT"',
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
