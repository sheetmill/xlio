"""What Excel writes into cells' formats when it converts a table to a range.

    uv run python -m capture.table_convert mac                      # captures/table_convert.tsv
    uv run python -m capture.table_convert write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.table_convert read JOB_DIR RESULT_DIR  # windows/table_convert.tsv

Each case's base (XlsxWriter's, sheet ``Data``) holds one table at B2:E7 (a header row, five data
rows; with a total row, B2:E8) with its style and options already set, so Excel only converts it.
A person's route on both platforms: a cell of the table selected, Convert to Range, the question
answered with Return. On Windows by the job format's ``press_keys`` (Table Design's key tips,
Alt, J, T, G, Enter, as listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md);
on the Mac by System Events (``table_convert.applescript``: the ribbon's Table tab, Convert to
Range), and once by AppleScript's ``convert to range`` (the object model's ``Unlist``).
Cases (:data:`CASES`): TableStyleMedium2 with row stripes (Excel's default); Light1, Light9,
Medium9 and Dark1; Medium2 with first and last column, column stripes and a total row; no style;
the file's own style (``Mine``: a whole-table border, row stripes two rows high, a header font
and number format); cells with their own fill, bold and border; a hidden data row. Recorded per
case: every record of ``styles.xml`` (fonts, fills, borders, number formats, the cell formats,
the named styles' formats, ``cellStyles``, ``dxfs``, ``tableStyles``), each cell's ``s`` over
A1:G9, and the sheet's ``tableParts`` and table parts.
"""

from __future__ import annotations

import datetime
import io
import re
import subprocess
import zipfile
from pathlib import Path
from typing import Any

from capture import apply_job, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "table_convert"
COLUMNS = ["case", "kind", "index", "xml"]
LISTS = {"numFmts": "numFmt", "fonts": "font", "fills": "fill", "borders": "border",
         "cellStyleXfs": "xf", "cellXfs": "xf", "cellStyles": "cellStyle", "dxfs": "dxf",
         "tableStyles": "tableStyle"}  # fmt: skip
REFS = [f"{c}{r}" for r in range(1, 10) for c in "ABCDEFG"]
HEADER = ["Item", "Qty", "Price", "Total"]
ROWS = [["a", 1, 2.5, 2.5], ["b", 2, 3.5, 7], ["c", 3, 4.5, 13.5], ["d", 4, 5.5, 22],
        ["e", 5, 6.5, 32.5]]  # fmt: skip

# case -> (options for XlsxWriter's add_table, extras: "own", "hidden", "mine")
CASES: dict[str, tuple[dict[str, Any], tuple[str, ...]]] = {
    "medium2": ({"style": "Table Style Medium 2"}, ()),
    "light1": ({"style": "Table Style Light 1"}, ()),
    "light9": ({"style": "Table Style Light 9"}, ()),
    "medium9": ({"style": "Table Style Medium 9"}, ()),
    "dark1": ({"style": "Table Style Dark 1"}, ()),
    "every option": (
        {
            "style": "Table Style Medium 2",
            "first_column": True,
            "last_column": True,
            "banded_columns": True,
            "total_row": True,
        },
        (),
    ),
    "no style": ({"style": None}, ()),
    "own style": ({"style": "Table Style Medium 2"}, ("mine",)),
    "own formats": ({"style": "Table Style Medium 2"}, ("own",)),
    "hidden row": ({"style": "Table Style Medium 2"}, ("hidden",)),
}
# The Mac's object model twin, on the default style.
MAC_SCRIPT = {"medium2 script": CASES["medium2"]}

MINE = (
    '<tableStyles count="1" defaultTableStyle="TableStyleMedium2" '
    'defaultPivotStyle="PivotStyleLight16"><tableStyle name="Mine" pivot="0" count="3">'
    '<tableStyleElement type="wholeTable" dxfId="{0}"/>'
    '<tableStyleElement type="headerRow" dxfId="{1}"/>'
    '<tableStyleElement type="firstRowStripe" size="2" dxfId="{2}"/></tableStyle></tableStyles>'
)
MINE_DXFS = (
    '<dxf><border><left style="thin"><color rgb="FF0000FF"/></left><right style="thin">'
    '<color rgb="FF0000FF"/></right><top style="thin"><color rgb="FF0000FF"/></top><bottom '
    'style="thin"><color rgb="FF0000FF"/></bottom><horizontal style="hair"><color '
    'rgb="FF00FF00"/></horizontal></border></dxf>'
    '<dxf><font><b/><i/><color theme="5"/></font><numFmt numFmtId="164" formatCode="@"/>'
    "</dxf>"
    '<dxf><fill><patternFill patternType="solid"><bgColor theme="4" tint="0.79998168889431442"/>'
    "</patternFill></fill></dxf>"
)


def _book(path: Path, options: dict[str, Any], extras: tuple[str, ...]) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    data = [list(r) for r in ROWS]
    last = 7 if not options.get("total_row") else 8
    table: dict[str, Any] = {"data": data, "columns": [{"header": h} for h in HEADER]}
    table.update({k: v for k, v in options.items() if k != "style"})
    if options.get("style") is None:
        table["style"] = None
    else:
        table["style"] = options["style"]
    if options.get("total_row"):
        table["columns"][0]["total_string"] = "Total"
        table["columns"][3]["total_function"] = "sum"
    ws.add_table(f"B2:E{last}", table)
    if "own" in extras:
        ws.write(3, 2, 2, wb.add_format({"bg_color": "#FFFF00"}))  # C4
        ws.write(4, 3, 4.5, wb.add_format({"bold": True}))  # D5
        ws.write(2, 4, 7, wb.add_format({"top": 2, "left": 2}))  # E3
    if "hidden" in extras:
        ws.set_row(4, None, None, {"hidden": True})  # row 5
    wb.close()
    if "mine" in extras:
        _with_mine(path)


def _with_mine(path: Path) -> None:
    """The workbook with ``Mine`` in its ``tableStyles`` and the table using it."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    styles = parts["xl/styles.xml"].decode()
    m = re.search(r'<dxfs count="(\d+)"\s*/>|<dxfs count="(\d+)">(.*?)</dxfs>', styles, re.S)
    assert m is not None
    first = int(m[1] or m[2])
    inner = (m[3] or "") + MINE_DXFS
    styles = styles.replace(m[0], f'<dxfs count="{first + 3}">{inner}</dxfs>')
    mine = MINE.format(first, first + 1, first + 2)
    styles = re.sub(r"<tableStyles\b[^>]*/>|<tableStyles\b.*?</tableStyles>", mine, styles,
                    count=1, flags=re.S)  # fmt: skip
    parts["xl/styles.xml"] = styles.encode()
    table = parts["xl/tables/table1.xml"].decode()
    table = re.sub(r'<tableStyleInfo name="[^"]*"', '<tableStyleInfo name="Mine"', table)
    parts["xl/tables/table1.xml"] = table.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def records(data: bytes) -> list[list[str]]:
    """Every record of ``styles.xml``, each cell's ``s``, and the sheet's tables."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = z.namelist()
        styles = z.read("xl/styles.xml").decode()
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        tables = {n: z.read(n).decode() for n in names if n.startswith("xl/tables/")}
    out = []
    for name, tag in LISTS.items():
        m = re.search(rf"<{name}\b([^>]*?)(/>|>(.*?)</{name}>)", styles, re.S)
        if m is None:
            out.append(["count", name, "absent"])
            continue
        out.append(["list", name, _one_line(m[1].strip())])
        found = re.findall(rf"<{tag}\b[^>]*?/>|<{tag}\b[^>]*?>.*?</{tag}>", m[3] or "", re.S)
        out += [[tag, f"{name} {k}", _one_line(xml)] for k, xml in enumerate(found)]
    for ref in REFS:
        c = re.search(rf'<c r="{ref}"([^>]*)', sheet)
        s = re.search(r'\bs="(\d+)"', c[1]) if c else None
        out.append(["cell", ref, s[1] if s else ("" if c else "absent")])
    m = re.search(r"<tableParts\b.*?</tableParts>|<tableParts\b[^>]*/>", sheet, re.S)
    out.append(["sheet", "tableParts", m[0] if m else "absent"])
    for name, xml in sorted(tables.items()):
        out.append(["part", name, _one_line(xml)])
    return out


def _keys() -> dict[str, object]:
    keys: list[object] = [{"key": "alt"}, {"wait": 1}, "j", {"wait": 1}, "t", {"wait": 1}, "g",
                          {"wait": 2}, {"key": "enter"}, {"wait": 2}]  # fmt: skip
    return {"op": "press_keys", "sheet": "Data", "select": "Data!C4", "keys": keys}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("table_convert: open a workbook holding a table, convert it to a range by "
               "Table Design's Convert to Range (keystrokes) and save an .xlsx copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    built = {}
    for k, (case, (options, extras)) in enumerate(CASES.items()):
        built[case] = out / f"table_convert_{k}.xlsx"
        _book(built[case], options, extras)
    steps = {case: [_keys()] for case in CASES}
    return apply_job.write(job_id, out, purpose, steps, built)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/table_convert.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of each case's base (built by",
              "  capture/table_convert.py), converts its table to a range by Table Design's",
              "  Convert to Range (keystrokes) and saves an .xlsx copy"]  # fmt: skip
    steps = {case: [_keys()] for case in CASES}
    return apply_job.read(SUITE, "capture/table_convert.py", method, job, result, steps, records)


def mac() -> Path:
    """The Mac capture: ``tests/captures/table_convert.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    cases = {**{c: ("ui", v) for c, v in CASES.items()},
             **{c: ("script", v) for c, v in MAC_SCRIPT.items()}}  # fmt: skip
    for k, (case, (route, (options, extras))) in enumerate(cases.items()):
        src, out = CONTAINER / f"xlio_convert_in{k}.xlsx", CONTAINER / f"xlio_convert_out{k}.xlsx"
        _book(src, options, extras)
        out.unlink(missing_ok=True)
        try:
            run = subprocess.run(
                ["osascript", str(HERE / "table_convert.applescript"), str(src), str(out), route,
                 "C4"],
                capture_output=True, text=True, check=False, timeout=int(TIME_LIMIT),
            )  # fmt: skip
            if run.returncode != 0 or not out.exists():
                said = re.search(r"error: (.*)", run.stderr)
                error = _one_line(said[1] if said else run.stderr)
                print(case, "refused:", error, flush=True)
                lines.append("\t".join([case, "refused", "", error[:300]]))
            else:
                lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
        finally:
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    head = [
        f"# suite: {SUITE} (capture/table_convert.py mac); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's base built by "
        "capture/table_convert.py, its table converted to a range through the ribbon's Table "
        "tab by System Events (or AppleScript's convert to range, where the case says) "
        "(table_convert.applescript), and the workbook saved",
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
