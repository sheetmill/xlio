"""What Excel reads of shared strings whose elements carry a prefix, some entries without it.

    uv run python -m capture.strings_prefix write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.strings_prefix read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.strings_prefix mac                      # <suite>.tsv

A workbook of two texts (A1 ``old``, A2 ``new``) whose shared strings are written under the prefix
``x`` as other programs write them (``<x:sst>``): every entry under it (``prefixed``); the second
without it, and so in no namespace (``second_bare``); the first (``first_bare``); both
(``both_bare``); and the part of a workbook without texts, one empty element (``empty``,
``empty_prefixed``; A1 and A2 are numbers). Each case is opened, with Excel's alerts off, and an
``.xlsx`` copy saved. Recorded per case: the cells of the copy and its shared strings; a workbook
Excel opens only after a repair is ``refused``.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import xlio
from capture import apply_job, cli, pivot_totals

SUITE = "strings_prefix"
_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_X = f'xmlns:x="{_MAIN}"'
_FULL, _BARE = "<x:si><x:t>{0}</x:t></x:si>", "<si><t>{0}</t></si>"
CASES: dict[str, str] = {
    "prefixed": f"<x:sst {_X}>{_FULL.format('old')}{_FULL.format('new')}</x:sst>",
    "second_bare": f"<x:sst {_X}>{_FULL.format('old')}{_BARE.format('new')}</x:sst>",
    "first_bare": f"<x:sst {_X}>{_BARE.format('old')}{_FULL.format('new')}</x:sst>",
    "both_bare": f"<x:sst {_X}>{_BARE.format('old')}{_BARE.format('new')}</x:sst>",
    "empty": f'<sst xmlns="{_MAIN}"/>',
    "empty_prefixed": f"<x:sst {_X}/>",
}


def _base(case: str) -> bytes:
    import xlsxwriter

    made = io.BytesIO()
    book = xlsxwriter.Workbook(made, {"in_memory": True})
    sheet = book.add_worksheet("Data")
    sheet.write_column("A1", ["old", "new"])
    book.close()
    out = io.BytesIO()
    with zipfile.ZipFile(made) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename == "xl/sharedStrings.xml":
                body = ('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
                        + CASES[case]).encode()  # fmt: skip
            elif info.filename == "xl/worksheets/sheet1.xml" and case.startswith("empty"):
                body = body.replace(b' t="s"', b"")
            dst.writestr(info, body)
    return out.getvalue()


def records(data: bytes) -> list[list[str]]:
    with xlio.open(io.BytesIO(data)) as book:
        rows = [["cell", f"{c.row},{c.column}", repr(c.value)] for c in book["Data"].cells()]
        part = "xl/sharedStrings.xml"
        texts = book.parts.read(part).decode() if part in book.parts else ""
    entries = re.findall(r"<si>.*?</si>", texts, re.S)
    return rows + [["string", str(k), entry] for k, entry in enumerate(entries)]


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [] for case in CASES}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose shared strings carry a prefix, some entries without it, "
        "and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/strings_prefix.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/strings_prefix.py) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/strings_prefix.py", method, job, result, _steps(),
                          records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/strings_prefix.tsv``."""
    method = (
        "each case's base (written by capture/strings_prefix.py) opened through AppleScript with "
        "alerts off, and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/strings_prefix.py", list(CASES), _base,
                                      lambda _: None, method, records,
                                      body=lambda _: "")  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
