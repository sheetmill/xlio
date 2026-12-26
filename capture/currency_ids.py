"""The code a file keeps beside a currency format's id once an amount is typed under a region.

    uv run python -m capture.currency_ids write REGION JOB_ID OUT_DIR    # a Windows job
    uv run python -m capture.currency_ids read REGION JOB_DIR RESULT_DIR
    uv run python -m capture.currency_ids mac REGION

Excel writes a code beside ids 5 to 8 and 41 to 44, in the layout of the region it runs in. Each
source (:data:`SOURCES`) has a cell in each of these ids: with en-US's codes beside them
(``dollar``), with Germany's (``euro``), with none (``bare``), or it has no such cell (``none``).
Under a region (``de``, Germany's settings, or ``en``, en-US's) two amounts in the region's currency
are typed into other cells, and the workbook is saved: by Ctrl+S in Windows, over a copy a job made,
since a job's own save writes en-US's layouts whatever the region; through AppleScript on the Mac.
The Windows job of ``de`` names its region (the job format, version 1, "Regional settings":
https://github.com/sheetmill/sheetmill/blob/ca2257405f8ae08b75033d49800a7e548956a1d3/docs/capture-jobs.md).
Rows: what the cells show and their formats before and after, and each cell's id and code in the
file, in ``currency_ids_<region>.tsv``.
"""

from __future__ import annotations

import datetime
import hashlib
import io
import json
import os
import sys
import zipfile
from pathlib import Path
from xml.sax.saxutils import escape as xml_escape

from capture import cli
from capture.chart_theme_version import regional_settings
from capture.csv_job import REQUIRES
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _osascript, _quoted, _stopped, escape
from capture.text_region import REGIONS, _typed

IDS = (5, 6, 7, 8, 41, 42, 43, 44)
DOLLAR = {
    5: '"$"#,##0_);\\("$"#,##0\\)', 6: '"$"#,##0_);[Red]\\("$"#,##0\\)',
    7: '"$"#,##0.00_);\\("$"#,##0.00\\)', 8: '"$"#,##0.00_);[Red]\\("$"#,##0.00\\)',
    41: '_(* #,##0_);_(* \\(#,##0\\);_(* "-"_);_(@_)',
    42: '_("$"* #,##0_);_("$"* \\(#,##0\\);_("$"* "-"_);_(@_)',
    43: '_(* #,##0.00_);_(* \\(#,##0.00\\);_(* "-"??_);_(@_)',
    44: '_("$"* #,##0.00_);_("$"* \\(#,##0.00\\);_("$"* "-"??_);_(@_)',
}  # fmt: skip
EURO = {
    5: '#,##0\\ "€";\\-#,##0\\ "€"', 6: '#,##0\\ "€";[Red]\\-#,##0\\ "€"',
    7: '#,##0.00\\ "€";\\-#,##0.00\\ "€"', 8: '#,##0.00\\ "€";[Red]\\-#,##0.00\\ "€"',
    41: '_-* #,##0_-;\\-* #,##0_-;_-* "-"_-;_-@_-',
    42: '_-* #,##0\\ "€"_-;\\-* #,##0\\ "€"_-;_-* "-"\\ "€"_-;_-@_-',
    43: '_-* #,##0.00_-;\\-* #,##0.00_-;_-* "-"??_-;_-@_-',
    44: '_-* #,##0.00\\ "€"_-;\\-* #,##0.00\\ "€"_-;_-* "-"??\\ "€"_-;_-@_-',
}  # fmt: skip
SOURCES: dict[str, dict[int, str] | None] = {
    "dollar": DOLLAR, "euro": EURO, "bare": {}, "none": None,
}  # fmt: skip
TYPED = {"de": ("5 €", "1,50 €"), "en": ("$5", "$1.50")}
CELLS = [*(f"A{k}" for k in range(1, 9)), "C1", "C2"]
COLUMNS = ["source", "cell", "shown_before", "format_before", "shown_after", "format_after",
           "saved_id", "saved_code"]  # fmt: skip
_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_DOC = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_PKG = "http://schemas.openxmlformats.org/package/2006/"
_TYPE = "application/vnd.openxmlformats-officedocument.spreadsheetml."


def source(codes: dict[int, str] | None) -> bytes:
    """A workbook with -1234.5 in A1:A8, in each id with the code ``codes`` gives it."""
    held = codes or {}
    numbers = "".join(
        f'<numFmt numFmtId="{i}" formatCode="{xml_escape(c, {chr(34): "&quot;"})}"/>'
        for i, c in held.items()
    )
    xf = '<xf numFmtId="{}" fontId="0" fillId="0" borderId="0" xfId="0"{}/>'
    xfs = xf.format(0, "") + "".join(xf.format(i, ' applyNumberFormat="1"') for i in IDS)
    rows = "".join(
        f'<row r="{k}"><c r="A{k}"{"" if codes is None else f" s={chr(34)}{k}{chr(34)}"}>'
        "<v>-1234.5</v></c></row>"
        for k in range(1, 9)
    )
    parts = {
        "[Content_Types].xml": f'<Types xmlns="{_PKG}content-types"><Default Extension="rels" '
        'ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
        f'<Override PartName="/xl/workbook.xml" ContentType="{_TYPE}sheet.main+xml"/>'
        f'<Override PartName="/xl/worksheets/sheet1.xml" ContentType="{_TYPE}worksheet+xml"/>'
        f'<Override PartName="/xl/styles.xml" ContentType="{_TYPE}styles+xml"/></Types>',
        "_rels/.rels": f'<Relationships xmlns="{_PKG}relationships"><Relationship Id="rId1" '
        f'Type="{_DOC}/officeDocument" Target="xl/workbook.xml"/></Relationships>',
        "xl/workbook.xml": f'<workbook xmlns="{_MAIN}" xmlns:r="{_DOC}"><sheets><sheet '
        'name="Sheet1" sheetId="1" r:id="rId1"/></sheets></workbook>',
        "xl/_rels/workbook.xml.rels": f'<Relationships xmlns="{_PKG}relationships"><Relationship '
        f'Id="rId1" Type="{_DOC}/worksheet" Target="worksheets/sheet1.xml"/><Relationship '
        f'Id="rId2" Type="{_DOC}/styles" Target="styles.xml"/></Relationships>',
        "xl/worksheets/sheet1.xml": f'<worksheet xmlns="{_MAIN}"><cols><col min="1" max="3" '
        f'width="24" customWidth="1"/></cols><sheetData>{rows}</sheetData></worksheet>',
        "xl/styles.xml": f'<styleSheet xmlns="{_MAIN}">'
        + (f'<numFmts count="{len(held)}">{numbers}</numFmts>' if held else "")
        + '<fonts count="1"><font><sz val="11"/><name val="Aptos Narrow"/></font></fonts>'
        '<fills count="2"><fill><patternFill patternType="none"/></fill><fill><patternFill '
        'patternType="gray125"/></fill></fills><borders count="1"><border/></borders>'
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'
        f'</cellStyleXfs><cellXfs count="9">{xfs}</cellXfs><cellStyles count="1"><cellStyle '
        'name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>',
    }
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for name, text in parts.items():
            z.writestr(name, text.encode("utf-8"))
    return out.getvalue()


def saved(data: bytes) -> dict[str, tuple[str, str]]:
    """Cell -> its format's id and the code the file has beside it."""
    import xlio

    with xlio.open(io.BytesIO(data)) as book:
        formats = book.styles.cell_formats
        return {
            f"{chr(64 + c.column)}{c.row}": (
                str(formats[c.style].number_format_id),
                formats[c.style].number_format or "",
            )
            for c in book.sheets[0].cells()
        }


def _lines(name: str, before: list[list[str]], after: list[list[str]], data: bytes) -> list[str]:
    held = saved(data)
    return ["\t".join([name, ref, *map(escape, b), *map(escape, a),
                       *map(escape, held.get(ref, ("", "")))])
            for ref, b, a in zip(CELLS, before, after, strict=True)]  # fmt: skip


def write(region: str, job_id: str, out: Path) -> Path:
    """The Windows job of one region."""
    folder = out / job_id
    (folder / "files").mkdir(parents=True)
    books = []
    for name, codes in SOURCES.items():
        (folder / "files" / f"{name}.xlsx").write_bytes(source(codes))
        props = ["text", "number_format"]
        books.append({"file": f"{name}.xlsx", "steps": [
            {"op": "open"},
            {"op": "read", "id": "a_before", "range": "Sheet1!A1:A8", "props": props},
            {"op": "read", "id": "c_before", "range": "Sheet1!C1:C2", "props": props},
            {"op": "save_as", "name": f"{name}.saved.xlsx", "format": "xlsx"},
            *({"op": "type_keys", "id": f"typed_{k}", "range": f"Sheet1!C{k}",
               "text": [text, {"key": "enter"}]} for k, text in enumerate(TYPED[region], 1)),
            {"op": "read", "id": "a_after", "range": "Sheet1!A1:A8", "props": props},
            {"op": "read", "id": "c_after", "range": "Sheet1!C1:C2", "props": props},
            {"op": "press_keys", "id": "saved", "sheet": "Sheet1", "select": "C3",
             "keys": [{"chord": ["ctrl", "s"]}, {"wait": 3}]},
        ]})  # fmt: skip
    job = {
        "schema": 1, "job_id": job_id, "package": "xlio",
        "purpose": f"the codes beside currency ids once an amount is typed, region {region}",
        "requires": REQUIRES, "limits": {"job_seconds": 900, "step_seconds": 120}, "audit": False,
        **REGIONS[region], "workbooks": books,
    }  # fmt: skip
    (folder / "job.json").write_text(json.dumps(job, indent=1, ensure_ascii=False) + "\n", "utf-8")
    return folder


def _write(region: str, folder: Path, head: list[str], lines: list[str]) -> Path:
    out = folder / f"currency_ids_{region}.tsv"
    write_capture(out, [*head, "\t".join(COLUMNS), *lines])
    return out


def read(region: str, job: Path, result: Path) -> Path:
    """``tests/captures/windows/currency_ids_<region>.tsv`` and its job."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    header = outcome["header"]
    if outcome.get("status") != "ok":
        sys.exit(f"the job did not end ok: {outcome.get('status')!r}")
    if header["manifest_sha256"] != hashlib.sha256((job / "job.json").read_bytes()).hexdigest():
        sys.exit("the result's manifest_sha256 is not this job's manifest")
    lines: list[str] = []
    for name, book in zip(SOURCES, outcome["workbooks"], strict=True):
        steps = {s.get("id"): s.get("result") for s in book["steps"]}

        def grid(when: str, held: dict[str, dict[str, list[list[str]]]] = steps) -> list[list[str]]:
            return [[str(r["text"][k][0] or ""), str(r["number_format"][k][0])]
                    for r in (held[f"a_{when}"], held[f"c_{when}"])
                    for k in range(len(r["text"]))]  # fmt: skip

        data = (result / "artifacts" / f"{name}.saved.xlsx").read_bytes()
        lines += _lines(name, grid("before"), grid("after"), data)
    text = json.dumps(header, indent=1, sort_keys=True, ensure_ascii=False)
    out = _write(region, CAPTURES / "windows", [
        f"# suite: currency_ids_{region}",
        "# generator: capture/currency_ids.py",
        "# method: the job beside this file opens each source, types two amounts and saves with",
        "#   Ctrl+S; the cells read before and after, and the saved file's ids and codes",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in text.splitlines()),
    ], lines)  # fmt: skip
    out.with_suffix(".job.json").write_bytes((job / "job.json").read_bytes())
    return out


def _excel(body: str) -> str:
    run = _osascript(f'tell application "Microsoft Excel"\n{body}\nend tell')
    if run.returncode:
        sys.exit(run.stderr.strip())
    return run.stdout.rstrip("\n")


def _shown() -> list[list[str]]:
    return [[_excel(f"return string value of range {_quoted(ref)} of active sheet"),
             _excel(f"return number format of range {_quoted(ref)} of active sheet")]
            for ref in CELLS]  # fmt: skip


def mac(region: str) -> Path:
    """The Mac capture, in Excel already started under ``region``."""
    if not os.environ.get("CAPTURE_LOCALE"):
        sys.exit("the settings Excel runs under are given in CAPTURE_LOCALE")
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines: list[str] = []
    for name, codes in SOURCES.items():
        src, copy = CONTAINER / f"xlio_{name}.xlsx", CONTAINER / f"xlio_{name}_saved.xlsx"
        copy.unlink(missing_ok=True)
        src.write_bytes(source(codes))
        try:
            _excel(f"set display alerts to false\nset enable autocomplete to false\nactivate\n"
                   f"open workbook workbook file name {_quoted(str(src))}\ndelay 1")  # fmt: skip
            before = _shown()
            for k, text in enumerate(TYPED[region], 1):
                _excel(f'activate\nselect range "C{k}" of active sheet\ndelay 0.3')
                if why := _stopped():
                    sys.exit(why)
                keys = "\n".join(_typed(text))
                _osascript(f'tell application "System Events"\n{keys}\nend tell\ndelay 0.5')
            after = _shown()
            _excel(f"save workbook as active workbook filename {_quoted(str(copy))} "
                   "file format workbook normal file format")  # fmt: skip
            lines += _lines(name, before, after, copy.read_bytes())
        finally:
            _osascript('tell application "Microsoft Excel"\nclose active workbook saving no\n'
                       "set display alerts to true\nend tell")  # fmt: skip
            src.unlink(missing_ok=True)
            copy.unlink(missing_ok=True)
    return _write(region, CAPTURES, [
        f"# suite: currency_ids_{region} (capture/currency_ids.py mac {region}); "
        f"Excel {version} for Mac",
        edition_line(),
        "# locale (the regional settings Excel ran under, as given in CAPTURE_LOCALE): "
        + regional_settings(),
        f"# captured: {datetime.date.today()}; method: each source opened, two amounts typed, "
        "saved as a copy through AppleScript; the cells read before and after, and the copy",
    ], lines)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (write, ["region=de|en", "job_id", "out:path"], "write a region's Windows job"),
        "read": (read, ["region=de|en", "job:path", "result:path"], "read a region's result"),
        "mac": (mac, ["region=de|en"], "run the capture in Excel for Mac"),
    })  # fmt: skip
