"""How Excel writes sheets it adds, moves, hides, colors and activates, and names it defines.

    uv run python -m capture.book_apply mac                     # tests/captures/book_apply.tsv
    uv run python -m capture.book_apply write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.book_apply read JOB_DIR RESULT_DIR  # .../windows/book_apply.tsv

XlsxWriter builds a base workbook (sheets ``One``, ``Two`` and ``Three``; a name ``Rate`` for the
workbook, a name ``Local`` on ``Two`` and on ``Three``, and a print area on ``Three``); Excel opens
it and saves a copy, kept as ``tests/files/excel/book_base.xlsx``. Each case (:data:`CASES`)
opens a copy of that file, runs statements of Excel's AppleScript dictionary
(``style_apply.applescript``) and saves it: a worksheet added at the end, at the beginning,
named, twice, or after the first; a sheet moved; hidden, very hidden, shown again; a tab
colored; another sheet activated; names added for the workbook and for a sheet, changed and
deleted, with constants and formulas; and names Excel may refuse, each in its own case (a case
Excel refuses is recorded as ``refused``, with its error). Recorded per case: the workbook
part's ``bookViews``, ``sheets`` and ``definedNames``; each sheet's part, ``sheetPr`` and
``sheetViews``, in the workbook's order; the whole of every worksheet part the base lacks;
the workbook's relationships, ``[Content_Types].xml`` and ``docProps/app.xml``'s
``HeadingPairs`` and ``TitlesOfParts``; and the package's part names.

The Windows job (``capture/apply_job.py``) runs the cases the job format can make
(:data:`WINDOWS_CASES`: another sheet activated, through ``view``) on the same file and records
the same columns. The format's operations that add, move, hide, color and select sheets and add,
change or delete names came later: ``capture/book_ops.py`` runs those cases on both platforms.
"""

from __future__ import annotations

import datetime
import io
import posixpath
import re
import subprocess
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.fixtures import OUTPUT, strip
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version, save_copy

SUITE = "book_apply"
BASE = OUTPUT / "book_base.xlsx"
COLUMNS = ["case", "kind", "index", "xml"]
WB = "active workbook"


def _sheet(name: str) -> str:
    return f'worksheet "{name}" of {WB}'


def _name(name: str, refers: str, scope: str = WB) -> str:
    return (
        f'make new named item at {scope} with properties {{name:"{name}", references:"{refers}"}}'
    )


# Names Excel's own rules may refuse: each is added for the workbook, in its own case.
NAMES = {
    "A1": "A1", "R1C1": "R1C1", "R": "R", "C": "C", "r lower": "r", "RC": "RC", "R2": "R2",
    "C3": "C3", "digit first": "1st", "space": "a b", "hyphen": "a-b", "TRUE": "TRUE",
    "duplicate": "Rate", "duplicate other case": "RATE", "underscore first": "_under",
    "backslash first": "\\\\back", "dot": "dot.name", "question mark": "x?",
    "cell ABC1234": "ABC1234", "past XFD": "XFE1", "255 characters": "N" * 255,
    "256 characters": "N" * 256, "accented": "été", "empty": "", "Print_Area": "Print_Area",
    "xlnm prefix": "_xlnm.Thing",
}  # fmt: skip

CASES: dict[str, list[str]] = {
    "base": [],
    "add end": [f"make new worksheet at end of {WB}"],
    "add beginning": [f"make new worksheet at beginning of {WB}"],
    "add named": [f'make new worksheet at end of {WB} with properties {{name:"Extra"}}'],
    "add two": [f"make new worksheet at end of {WB}", f"make new worksheet at end of {WB}"],
    "add after first": [f'make new worksheet at after {_sheet("One")}'],
    "move last to first": [f'move {_sheet("Three")} to beginning of {WB}'],
    "move first after second": [f'move {_sheet("One")} to after {_sheet("Two")}'],
    "hide": [f'set visible of {_sheet("Two")} to sheet hidden'],
    "very hide": [f'set visible of {_sheet("Two")} to sheet very hidden'],
    "hide show": [f'set visible of {_sheet("Two")} to sheet hidden',
                  f'set visible of {_sheet("Two")} to sheet visible'],
    "hide active": [f'set visible of {_sheet("One")} to sheet hidden'],
    "tab color": [f'set color of sheet tab of {_sheet("Two")} to {{255, 0, 0}}'],
    "tab color index": [f'set color index of sheet tab of {_sheet("Two")} to 3'],
    "activate second": [f'activate object {_sheet("Two")}'],
    "activate third": [f'activate object {_sheet("Three")}'],
    "name add book": [_name("Total", "=Two!$A$1:$A$3")],
    "name add sheet": [_name("Here", "=One!$B$2", _sheet("One"))],
    "name add constant": [_name("Half", "=0.5")],
    "name add formula": [_name("Sum3", "=SUM(One!$A$1:$A$3)")],
    "name change": [f'set references of named item "Rate" of {WB} to "=One!$B$1"'],
    "name delete": [f'delete named item "Rate" of {WB}'],
    "name delete sheet": [f'delete named item "Two!Local" of {WB}'],
    **{f"name {case}": [_name(name, "=One!$A$1")] for case, name in NAMES.items()},
}  # fmt: skip


WINDOWS_CASES: dict[str, list[dict[str, object]]] = {
    "base": [],
    "activate second": [{"op": "view", "sheet": "Two"}],
    "activate third": [{"op": "view", "sheet": "Three"}],
}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("book_apply: open a workbook Excel saved, activate another sheet and save an "
               ".xlsx copy")  # fmt: skip
    return apply_job.write(job_id, out, purpose, WINDOWS_CASES, BASE)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/book_apply.tsv`` and its job."""
    with zipfile.ZipFile(BASE) as z:
        base = set(z.namelist())
    method = ["method: the job beside this file opens a copy of tests/files/excel/book_base.xlsx",
              "  per case through the object model, activates a sheet (view) and saves an .xlsx",
              "  copy, read as the Mac capture is read"]  # fmt: skip
    return apply_job.read(SUITE, "capture/book_apply.py", method, job, result, WINDOWS_CASES,
                          lambda data: records(data, base))  # fmt: skip


def base_workbook(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    for k, name in enumerate(("One", "Two", "Three")):
        ws = wb.add_worksheet(name)
        ws.write_column(0, 0, [k + 1, k + 2, k + 3])
    wb.worksheets()[2].print_area("A1:B2")
    wb.define_name("Rate", "=One!$A$1")
    wb.define_name("Two!Local", "=Two!$A$1")
    wb.define_name("Three!Local", "=Three!$A$2")
    wb.close()


def _one_line(text: str) -> str:
    return text.replace("\r", "\\r").replace("\n", "\\n").replace("\t", "\\t")


def _element(name: str, text: str) -> str:
    m = re.search(rf"<{name}\b[^>]*?/>|<{name}\b.*?</{name}>", text, re.S)
    return _one_line(m[0]) if m else "absent"


def records(data: bytes, base: set[str] | None = None) -> list[list[str]]:
    """(kind, index, xml) of a saved workbook's sheets, names and package records."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = z.namelist()
        book = z.read("xl/workbook.xml").decode()
        rels = z.read("xl/_rels/workbook.xml.rels").decode()
        types = z.read("[Content_Types].xml").decode()
        app = z.read("docProps/app.xml").decode() if "docProps/app.xml" in names else ""
        out = [["workbook", name, _element(name, book)]
               for name in ("bookViews", "sheets", "definedNames")]  # fmt: skip
        found = re.finditer(r'<Relationship Id="([^"]*)"[^>]*?Target="([^"]*)"', rels)
        targets = {m[1]: m[2] for m in found}
        for m in re.finditer(r'<sheet name="([^"]*)"[^>]*?r:id="([^"]*)"', book):
            part = posixpath.normpath(posixpath.join("xl", targets.get(m[2], "?")))
            sheet = z.read(part).decode() if part in names else ""
            out.append(["sheet", m[1], " | ".join(
                [part, _element("sheetPr", sheet), _element("sheetViews", sheet)])])  # fmt: skip
        for name in names:
            if base is not None and name not in base and name.startswith("xl/worksheets/"):
                out.append(["part", name, _one_line(z.read(name).decode())])
    out.append(["rels", "", _one_line(rels)])
    out.append(["types", "", _one_line(types)])
    out += [["app", n, _element(n, app)] for n in ("HeadingPairs", "TitlesOfParts")]
    out.append(["parts", "", " ".join(sorted(names))])
    return out


def mac() -> Path:
    """The Mac capture: ``tests/captures/book_apply.tsv``, and the base fixture."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built, saved = CONTAINER / "xlio_book_built.xlsx", CONTAINER / "xlio_book_base.xlsx"
    lines = []
    try:
        base_workbook(built)
        error = save_copy(built, saved)
        if error:
            raise SystemExit(f"Excel did not save the base: {error}")
        BASE.write_bytes(strip(saved.read_bytes()))
        with zipfile.ZipFile(saved) as z:
            base_parts = set(z.namelist())
        for k, (case, statements) in enumerate(CASES.items()):
            src, out = CONTAINER / f"xlio_book_in{k}.xlsx", CONTAINER / f"xlio_book_out{k}.xlsx"
            src.write_bytes(saved.read_bytes())
            out.unlink(missing_ok=True)
            try:
                run = subprocess.run(
                    ["osascript", str(HERE / "style_apply.applescript"), str(src), str(out),
                     *statements],
                    capture_output=True, text=True, check=False, timeout=int(TIME_LIMIT),
                )  # fmt: skip
                if run.returncode != 0 or not out.exists():
                    said = re.search(r"error: (.*)", run.stderr)
                    error = _one_line(said[1] if said else run.stderr)[:200]
                    lines.append("\t".join([case, "refused", "", error]))
                else:
                    rows = records(out.read_bytes(), base_parts)
                    lines += ["\t".join([case, *r]) for r in rows]
            finally:
                src.unlink(missing_ok=True)
                out.unlink(missing_ok=True)
            print(case, flush=True)
    finally:
        built.unlink(missing_ok=True)
        saved.unlink(missing_ok=True)
    head = [
        f"# suite: {SUITE} (capture/book_apply.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: the base saved by Excel "
        "(tests/files/excel/book_base.xlsx), each case's statements run through AppleScript "
        "(style_apply.applescript) and the workbook saved; the saved workbook part's sheets, "
        "names and views, each sheet's sheetPr and sheetViews, new worksheet parts, the "
        "relationships, content types, app properties and part names",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
