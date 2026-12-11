"""The records Excel keeps of a pivot table's source that ends below its data.

    uv run python -m capture.pivot_open_ranges write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_open_ranges read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_open_ranges mac                      # <suite>.tsv

Table ``r1`` of capture ``pivot_options`` (``tests/files/pivot_options/``: its source is
``Data!A1:D16``, 15 records), its cache's source changed in the file to whole columns, a range
ending some rows below the data or a defined name of whole columns, with a cell beside the columns,
a formatted empty cell or a formatted row below the data, or the source's last row emptied. Each
case is opened, its pivot table refreshed (on Windows by the job's ``refresh_pivot``, an operation
listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case as
``capture/pivot_layout_options.py`` records it: the cache and its records among the parts.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_layout_options, pivot_options, pivot_totals

SUITE = "pivot_open_ranges"
_WHOLE = 'ref="A1:D1048576" sheet="Data"'
# case: (the cache's source, what changes on the sheet of the source)
CASES: dict[str, tuple[str, str]] = {
    "whole": (_WHOLE, ""),
    "below": ('ref="A1:D25" sheet="Data"', ""),
    "one_below": ('ref="A1:D17" sheet="Data"', ""),
    "named": ('name="Both"', ""),
    "beside": (_WHOLE, "beside"),
    "formatted": (_WHOLE, "formatted"),
    "row_formatted": (_WHOLE, "row formatted"),
    "emptied": (_WHOLE, "emptied"),
    "emptied_exact": ('ref="A1:D16" sheet="Data"', "emptied"),
    "emptied_two_exact": ('ref="A1:D16" sheet="Data"', "emptied two"),
}


def _sheet(xml: str, change: str) -> str:
    """The sheet of the source with ``change`` made."""
    more = {"beside": '<row r="30"><c r="H30"><v>1</v></c></row>',
            "formatted": '<row r="30"><c r="B30" s="1"/></row>',
            "row formatted": '<row r="30" s="1" customFormat="1"/>'}.get(change)  # fmt: skip
    if more:
        return xml.replace("</sheetData>", f"{more}</sheetData>", 1)
    for row in {"emptied": [16], "emptied two": [15, 16]}.get(change, []):
        xml, n = re.subn(rf'<row r="{row}"[^>]*>.*?</row>', "", xml, count=1, flags=re.S)
        assert n == 1
    return xml


def _base(case: str) -> bytes:
    source, change = CASES[case]
    out = io.BytesIO()
    path = pivot_options.FILES / "r1.xlsx"
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotCache/pivotCacheDefinition\d+\.xml", info.filename):
                text, n = re.subn(r"<worksheetSource [^>]*/>", f"<worksheetSource {source}/>",
                                  body.decode("utf-8"))  # fmt: skip
                assert n == 1
                body = text.encode("utf-8")
            elif info.filename == "xl/worksheets/sheet1.xml":
                body = _sheet(body.decode("utf-8"), change).encode("utf-8")
            elif info.filename == "xl/workbook.xml" and "name=" in source:
                names = '<definedNames><definedName name="Both">Data!$A:$D</definedName>'
                body = body.replace(b"<calcPr", f"{names}</definedNames><calcPr".encode(), 1)
            elif info.filename == "xl/styles.xml" and "formatted" in change:
                body = _filled(body.decode("utf-8")).encode("utf-8")
            dst.writestr(info, body)
    return out.getvalue()


def _filled(xml: str) -> str:
    """The styles with cell format 1 filled gray."""
    records = re.search(r'<cellXfs count="(\d+)">(.*?)</cellXfs>', xml, re.S)
    assert records is not None
    forms = re.findall(r"<xf\b[^>]*?(?:/>|>.*?</xf>)", records[2], re.S)
    gray = '<xf numFmtId="0" fontId="0" fillId="1" borderId="0" xfId="0" applyFill="1"/>'
    forms[1:2] = [gray]
    made = f'<cellXfs count="{len(forms)}">{"".join(forms)}</cellXfs>'
    return xml[: records.start()] + made + xml[records.end() :]


def records(data: bytes) -> list[list[str]]:
    return pivot_layout_options.records(data)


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
        f"{SUITE}: open a workbook whose pivot table's source ends below its data, refresh the "
        "pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_open_ranges.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_open_ranges.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_open_ranges.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_open_ranges.tsv``."""
    method = (
        "each case's base (written by capture/pivot_open_ranges.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_open_ranges.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
