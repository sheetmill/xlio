"""What Excel writes refreshing pivot tables whose values field is placed among the row or column
fields beyond the shapes ``capture/pivot_options.py`` covers: first on the rows, between the row
fields in tabular form, beside page fields, beside two column fields, between column fields.

    uv run python -m capture.pivot_values_rows write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_values_rows read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_values_rows mac                      # <suite>.tsv

Each case's base is a table of capture ``pivot_options`` (``tests/files/pivot_options/``: ``rc``,
Region and Product on the rows, Year on the columns, Sum and Count of Amount; ``cc``, Product on
the rows, Region and Year on the columns, Count and Sum of Amount) with its values field moved
(``dataOnRows``, ``dataPosition``, as ``capture/pivot_options.py`` writes it), in tabular form
where the case says so (as ``capture/pivot_tabular.py`` writes it), Year moved from the columns
to the page axis where the case says so (``axis="axisPage"``, one ``pageField``, the location's
``rowPageCount`` and ``colPageCount``, as Excel writes a page field: ``tests/files/pivot_pages/``).
Each case is opened, its pivot table refreshed (on Windows by the job's ``refresh_pivot``, an
operation listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case:
the pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them, and
each cell's format resolved (``capture.pivot_formats.records``).
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_options, pivot_tabular, pivot_totals

SUITE = "pivot_values_rows"
# case: (its pivot_options base, the values field's axis and position, tabular, Year to the page)
CASES: dict[str, tuple[str, tuple[str, int], bool, bool]] = {
    "first": ("rc", ("rows", 0), False, False),
    "first_tab": ("rc", ("rows", 0), True, False),
    "first_page": ("rc", ("rows", 0), False, True),
    "first_page_tab": ("rc", ("rows", 0), True, True),
    "mid_tab": ("rc", ("rows", 1), True, False),
    "mid_page": ("rc", ("rows", 1), False, True),
    "mid_page_tab": ("rc", ("rows", 1), True, True),
    "last_page": ("rc", ("rows", 2), False, True),
    "last_tab": ("rc", ("rows", 2), True, False),
    "two_cols": ("cc", ("rows", 1), False, False),
    "two_cols_tab": ("cc", ("rows", 1), True, False),
    "cols_mid": ("cc", ("cols", 1), False, False),
    "cols_mid_tab": ("cc", ("cols", 1), True, False),
}


def _to_page(xml: str, field: int) -> str:
    """Column field ``field`` moved to the page axis, the only page field."""
    fields = list(re.finditer(r"<pivotField\b[^>]*>", xml))
    head = fields[field]
    assert 'axis="axisCol"' in head[0]
    xml = (
        xml[: head.start()]
        + head[0].replace('axis="axisCol"', 'axis="axisPage"')
        + xml[head.end() :]
    )
    m = re.search(r'<colFields count="\d+">(.*?)</colFields>', xml, re.S)
    assert m is not None
    xs = [x for x in re.findall(r'<field x="(-?\d+)"/>', m[1]) if x != str(field)]
    body = "".join(f'<field x="{x}"/>' for x in xs)
    xml = (
        xml[: m.start()]
        + (f'<colFields count="{len(xs)}">{body}</colFields>' if xs else "")
        + xml[m.end() :]
    )
    if "<colItems" not in xml:
        xml = xml.replace("</rowItems>", '</rowItems><colItems count="1"><i/></colItems>', 1)
    xml = re.sub(r"(<colItems\b.*?</colItems>)",
                 rf'\1<pageFields count="1"><pageField fld="{field}" hier="-1"/></pageFields>',
                 xml, count=1, flags=re.S)  # fmt: skip
    xml, n = re.subn(
        r"(<location\b[^>]*?)\s*/>", r'\1 rowPageCount="1" colPageCount="1"/>', xml, count=1
    )
    assert n == 1
    assert "<pageFields" in xml
    return xml


def _base(case: str) -> bytes:
    base, (axis, position), tabular, page = CASES[case]
    out = io.BytesIO()
    path = pivot_options.FILES / f"{base}.xlsx"
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                xml = pivot_options.patch(body.decode("utf-8"), [("values_at", axis, position)])
                if page:
                    xml = _to_page(xml, pivot_options.FIELDS.index("Year"))
                body = xml.encode("utf-8")
            dst.writestr(info, body)
    data = out.getvalue()
    return pivot_tabular.tabular(data) if tabular else data


def records(data: bytes) -> list[list[str]]:
    return pivot_options.records(data)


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
        f"{SUITE}: open a workbook whose pivot table holds its values field among the row or "
        "column fields, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_values_rows.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_values_rows.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_values_rows.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_values_rows.tsv``."""
    method = (
        "each case's base (written by capture/pivot_values_rows.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_values_rows.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
