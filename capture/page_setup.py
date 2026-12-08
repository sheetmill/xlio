"""What Excel writes for a sheet's page setup, margins, print options, headers and footers.

    uv run python -m capture.page_setup write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.page_setup read JOB_DIR RESULT_DIR  # windows/page_setup.tsv
    uv run python -m capture.page_setup mac                      # page_setup.tsv

Each case's base (XlsxWriter's, sheet ``Data``, texts in A1:C7) has one group of page setup
properties set through the object model: on Windows the job format's ``page_setup`` (the
``PageSetup`` properties, in the step's order), an operation of the format's version after the
one ``capture/apply_job.py`` cites; on the Mac AppleScript's ``page setup object`` of the sheet,
the same properties (margins in points). Cases (:data:`CASES`): landscape; A4 paper; a zoom of
75; one page wide and automatic tall; margins; a center header and footers with codes; print
gridlines, headings and centering; a first page number; over then down; black and white with
draft. Recorded per case: the sheet's ``sheetPr``, ``printOptions``, ``pageMargins``,
``pageSetup`` and ``headerFooter``, as saved, and its relationships' kinds.
"""

from __future__ import annotations

import datetime
import io
import re
import zipfile
from pathlib import Path
from typing import Any

from capture import apply_job, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _osascript, _quoted

SUITE = "page_setup"
CASES: dict[str, dict[str, Any]] = {
    "landscape": {"orientation": "landscape"},
    "a4": {"paper_size": 9},
    "zoom": {"zoom": 75},
    "fit wide": {"fit_to_pages_wide": 1, "fit_to_pages_tall": False},
    "margins": {"left_margin": 36, "right_margin": 36, "top_margin": 72, "bottom_margin": 72,
                "header_margin": 18, "footer_margin": 18},
    "headers": {"center_header": "&P", "left_footer": "&D", "right_footer": "Page &P of &N"},
    "options": {"print_gridlines": True, "print_headings": True, "center_horizontally": True,
                "center_vertically": True},
    "first page": {"first_page_number": 3},
    "order": {"order": "over_then_down"},
    "mono draft": {"black_and_white": True, "draft": True},
}  # fmt: skip
_MAC_PROPS = {
    "orientation": "orientation", "paper_size": "paper size", "zoom": "zoom",
    "fit_to_pages_wide": "fit to pages wide", "fit_to_pages_tall": "fit to pages tall",
    "left_margin": "left margin", "right_margin": "right margin", "top_margin": "top margin",
    "bottom_margin": "bottom margin", "header_margin": "header margin",
    "footer_margin": "footer margin", "center_horizontally": "center horizontally",
    "center_vertically": "center vertically", "print_gridlines": "print gridlines",
    "print_headings": "print headings", "black_and_white": "black and white", "draft": "draft",
    "first_page_number": "first page number", "order": "order", "center_header": "center header",
    "left_footer": "left footer", "right_footer": "right footer",
}  # fmt: skip
_MAC_VALUES: dict[object, str] = {"landscape": "landscape", "over_then_down": "over then down",
                                  9: "paper a4"}  # fmt: skip
ELEMENTS = ("sheetPr", "printOptions", "pageMargins", "pageSetup", "headerFooter")


def _book(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    for r in range(7):
        ws.write_row(r, 0, [f"{c}{r + 1}" for c in "ABC"])
    wb.close()


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / "page_setup_base.xlsx"
    _book(path)
    return dict.fromkeys(CASES, path)


def records(data: bytes) -> list[list[str]]:
    """The page setup elements, as saved, and the sheet's relationships' kinds."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = z.namelist()
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        rels_name = "xl/worksheets/_rels/sheet1.xml.rels"
        rels = z.read(rels_name).decode() if rels_name in names else ""
    out = []
    for name in ELEMENTS:
        m = re.search(rf"<{name}\b[^>]*/>|<{name}\b.*?</{name}>", sheet, re.S)
        out.append(["sheet", name, _one_line(m[0]) if m else "absent"])
    kinds = sorted(re.findall(r'Type="[^"]*/([^"/]*)"', rels))
    out.append(["rels", "kinds", " ".join(kinds) or "none"])
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [{"op": "page_setup", "sheet": "Data", **props}]
            for case, props in CASES.items()}  # fmt: skip


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (f"{SUITE}: open a workbook, set page setup properties through the object model, "
               "and save an .xlsx copy")  # fmt: skip
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/page_setup.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of the base (built by",
              "  capture/page_setup.py), sets each case's page setup properties (page_setup)",
              "  and saves an .xlsx copy"]  # fmt: skip
    return apply_job.read(SUITE, "capture/page_setup.py", method, job, result, _steps(), records)


def _mac_value(value: object) -> str:
    if isinstance(value, bool):
        return str(value).lower()
    if value in _MAC_VALUES:
        return _MAC_VALUES[value]
    return _quoted(value) if isinstance(value, str) else str(value)


def mac() -> Path:
    """The Mac capture: ``tests/captures/page_setup.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built = bases(CONTAINER / "page_setup_bases")
    lines = []
    for k, (case, props) in enumerate(CASES.items()):
        src, out = CONTAINER / f"xlio_page_in{k}.xlsx", CONTAINER / f"xlio_page_out{k}.xlsx"
        src.write_bytes(built[case].read_bytes())
        out.unlink(missing_ok=True)
        a, b = _quoted(src.name), _quoted(out.name)
        try:
            sets = "\n".join(
                f"set {_MAC_PROPS[key]} of page setup object of s to {_mac_value(value)}"
                for key, value in props.items()
            )
            scripts = [
                'tell application "Microsoft Excel"\nset display alerts to false\n'
                f"open workbook workbook file name {_quoted(str(src))}\nend tell\ndelay 1",
                'tell application "Microsoft Excel"\nset s to worksheet "Data" of active '
                f"workbook\n{sets}\nend tell",
                'tell application "Microsoft Excel" to save workbook as active workbook '
                f"filename {_quoted(str(out))} file format workbook normal file format",
            ]
            why = ""
            for script in scripts:
                done = _osascript(script)
                if done.returncode:
                    why = _one_line(done.stderr)
                    break
            if why or not out.exists():
                lines.append("\t".join([case, "refused", "", (why or "no copy")[:300]]))
            else:
                lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
        finally:
            _osascript('tell application "Microsoft Excel"\n'
                       f"if exists workbook {a} then close workbook {a} saving no\n"
                       f"if exists workbook {b} then close workbook {b} saving no\n"
                       "set display alerts to true\nend tell")  # fmt: skip
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    head = [
        f"# suite: {SUITE} (capture/page_setup.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: the base built by capture/page_setup.py, "
        "each case's properties set through AppleScript's page setup object, and an .xlsx copy "
        "saved",
        "\t".join(apply_job.COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
