"""Excel's default chart parts for Insert > Chart, by kind: xlio's chart templates' data.

    uv run python -m capture.chart_template write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.chart_template read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.chart_template extract RESULT_DIR       # src/xlio/data/chartTemplates
    uv run python -m capture.chart_template mac                      # <suite>.tsv
    uv run python -m capture.chart_template kinds_write JOB_ID OUT_DIR  # chart_kinds, Windows
    uv run python -m capture.chart_template kinds_read JOB_DIR RESULT_DIR
    uv run python -m capture.chart_template kinds_extract RESULT_DIR
    uv run python -m capture.chart_template kinds_mac
    uv run python -m capture.chart_template menus OUT                # Mac: the Insert > Chart menus

The base (``base``, written by XlsxWriter): sheet ``Data`` holds a header row and three rows of a
text column with a number column (``A1:B4``), and two number columns (``C1:D4``, ``C1`` blank, so
that Excel takes ``C`` as the x values and ``D1`` as the series' name) for a scatter chart. Each
case (``CASES``) selects its range and inserts a chart as a person does, and the workbook is saved
as an ``.xlsx`` copy. On Windows by the ribbon's key tips (the job format's ``press_keys``): Alt, N
(Insert), the chart type's gallery (``C1`` column or bar, ``N1`` line, ``Q`` pie, ``D`` scatter),
its first item by Enter, the 2-D bar row by Down twice. On the Mac by the menu bar's Insert > Chart
> Column, Bar, Line, Pie or X Y (Scatter), through System Events (which needs Accessibility), its
gallery's first item by Return where the menu item opens one. The ``_7`` cases (the suite
``chart_template_series``: ``series_write``, ``series_read``, ``series_mac``; its base has rows 6
to 81 as well) insert a column, line and scatter chart over seven series (``A6:H14``; ``J6:Q14``,
``J6`` blank; more rows than columns, so that the columns are the series), and ``barChart_col_60``
a column chart over sixty (``A20:BI81``), to show how Excel formats a series by its position. The
suite ``chart_kinds`` (``KINDS``) inserts the other kinds the same way, each its gallery's first
item: an area chart, a doughnut, a radar chart (over ``A1:B4``) and a stock chart (high, low and
close over ``F1:I5``, by day); on the Mac the doughnut is the Pie item's chart given the type
``doughnut`` through AppleScript. Recorded per case: the package's part names, the drawing and
chart parts and their relationships whole, and of the style and colors parts their SHA-256, size
and the values xlio's rules read (``measure``; ``measured_part`` makes a small part of them for the
tests). ``extract`` writes each template case's chart part, byte for byte as Excel for Windows
saved it, into ``src/xlio/data/chartTemplates/<case>/`` (the style and colors parts are not
shipped). ``menus`` lists the Insert > Chart menu's items on the Mac into ``OUT`` and saves
nothing. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import datetime
import hashlib
import io
import json
import re
import subprocess
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _quoted

SUITE = "chart_template"
ROWS: list[tuple[object, ...]] = [
    ("Region", "Sales", None, "Y"),
    ("East", 10, 1, 5),
    ("North", 20, 2, 7),
    ("West", 15, 3, 4),
]
DATA = Path(__file__).resolve().parent.parent / "src" / "xlio" / "data" / "chartTemplates"
# case: the range selected, the Windows key tips after Alt, N, and the Mac's Insert > Chart item
CASES: dict[str, tuple[str, list[object], str]] = {
    "barChart_col": ("A1:B4", ["C1", {"wait": 1}, {"key": "enter"}], "Column"),
    "barChart_bar": (
        "A1:B4",
        ["C1", {"wait": 1}, {"key": "down"}, {"key": "down"}, {"key": "enter"}],
        "Bar",
    ),
    "lineChart": ("A1:B4", ["N1", {"wait": 1}, {"key": "enter"}], "Line"),
    "pieChart": ("A1:B4", ["Q", {"wait": 1}, {"key": "enter"}], "Pie"),
    "scatterChart": ("C1:D4", ["D", {"wait": 1}, {"key": "enter"}], "X Y (Scatter)"),
}
# the same over seven series (rows 6 to 14) and over sixty (rows 20 to 81): how Excel formats each
# series by its position
SERIES = 7
ROWS_7 = 8
CASES.update({
    "barChart_col_7": ("A6:H14", CASES["barChart_col"][1], "Column"),
    "lineChart_7": ("A6:H14", CASES["lineChart"][1], "Line"),
    "scatterChart_7": ("J6:Q14", CASES["scatterChart"][1], "X Y (Scatter)"),
    "barChart_col_60": ("A20:BI81", CASES["barChart_col"][1], "Column"),
})  # fmt: skip
MANY = 60  # series of the last case: every variation of the colors part, and past them
TEMPLATES = ["barChart_col", "barChart_bar", "lineChart", "pieChart", "scatterChart"]
SUITES = {SUITE: TEMPLATES, f"{SUITE}_series": [c for c in CASES if c not in TEMPLATES]}
# the other kinds (suite chart_kinds): each its gallery's first item, by Downs (a gallery's Down
# goes a row of items at a time); the stock chart over a date column and three of numbers (F1:I5,
# high, low and close). On the Mac the doughnut is the Pie item's chart made a doughnut
_DOWN = {"key": "down"}
KINDS = {
    "areaChart": ("A1:B4", ["N1", {"wait": 1}, *[_DOWN] * 3, {"key": "enter"}], "Area"),
    "doughnutChart": ("A1:B4", ["Q", {"wait": 1}, *[_DOWN] * 2, {"key": "enter"}], "Pie"),
    "radarChart": ("A1:B4", ["I1", {"wait": 2}, *[_DOWN] * 4, {"key": "enter"}], "Radar"),
    "stockChart": ("F1:I5", ["I1", {"wait": 2}, *[_DOWN] * 2, {"key": "enter"}], "Stock"),
}
CASES.update(KINDS)
SUITES["chart_kinds"] = list(KINDS)
_MAC_AFTER = {"doughnutChart": "set chart type of c to doughnut\n"}
STOCK = [(12, 8, 10), (14, 9, 13), (13, 10, 11), (15, 11, 14)]  # high, low, close by day
_RECORDED = re.compile(r"xl/(charts|drawings)/.*|\[Content_Types\]\.xml")
_CS = "http://schemas.microsoft.com/office/drawing/2012/chartStyle"
_A = "http://schemas.openxmlformats.org/drawingml/2006/main"
# a style or colors part is measured, not recorded whole, and stays out of the repository: they are
# Microsoft's own authored style definitions, substantial ones, and a chart does not need them:
# Excel opens it without them and draws it alike (capture chart_add)
_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
_MEASURED = re.compile(r"xl/charts/(style|colors)\d+\.xml")
# the style entries whose values xlio's look rule reads (xlio._charts.styled)
_ENTRIES = ("legend", "title")


def _local(tag: str) -> str:
    return tag.rpartition("}")[2]


def _words(element: ET.Element) -> str:
    """A color as ``name:val``, each child after a slash (``schemeClr:tx1/lumMod:65000``)."""
    if any(len(c) for c in element):
        raise ValueError(f"a color nested deeper than one level: {_local(element.tag)}")
    return "/".join(f"{_local(e.tag)}:{e.get('val', '')}" for e in [element, *element])


def _entry(entry: ET.Element) -> str:
    """A style entry's references, font and text settings, in the part's order."""
    out = []
    for child in entry:
        name = _local(child.tag)
        if name in ("lnRef", "fillRef", "effectRef", "fontRef") and len(child) <= 1:
            out.append(f"{name}={child.get('idx', '')}")
            if len(child):
                out.append(f"color={_words(child[0])}")
        elif name == "defRPr" and not len(child):
            out.append("defRPr=" + ",".join(f"{k}:{v}" for k, v in child.attrib.items()))
        else:
            raise ValueError(f"a style entry's {name}: not measured")
    return " ".join(out)


def measure(name: str, data: bytes) -> list[list[str]]:
    """A style or colors part's rows: its SHA-256 and size, and the values xlio's rules read.

    A style part's ``id`` and its ``legend`` and ``title`` entries (``lnRef=0 ... fontRef=minor
    color=schemeClr:tx1/lumMod:65000 defRPr=sz:900,kern:1200``); a colors part's ``meth``,
    ``id``, colors (``schemeClr:accent1 ...``) and variations, one row each (``none`` for one
    with no change).
    """
    rows = [["sha256", name, hashlib.sha256(data).hexdigest()], ["size", name, str(len(data))]]
    root = ET.fromstring(data)
    if root.tag == f"{{{_CS}}}chartStyle":
        rows.append(["style", "id", root.get("id", "")])
        for entry in _ENTRIES:
            found = root.find(f"{{{_CS}}}{entry}")
            rows.append(["style", entry, "absent" if found is None else _entry(found)])
    elif root.tag == f"{{{_CS}}}colorStyle":
        rows += [["colors", "meth", root.get("meth", "")], ["colors", "id", root.get("id", "")]]
        colors = [_words(c) for c in root if c.tag.startswith(f"{{{_A}}}")]
        rows.append(["colors", "color", " ".join(colors)])
        for v in root:
            if v.tag == f"{{{_CS}}}variation":
                rows.append(["colors", "variation", "/".join(_words(c) for c in v) or "none"])
    else:
        raise ValueError(f"{name}: neither a style nor a colors part")
    return rows


def _element(words: str) -> str:
    """The XML of a color ``_words`` wrote."""
    (name, val), *children = (w.partition(":")[::2] for w in words.split("/"))
    inner = "".join(f'<a:{n} val="{v}"/>' for n, v in children)
    return f'<a:{name} val="{val}">{inner}</a:{name}>' if inner else f'<a:{name} val="{val}"/>'


def measured_part(case: str, part: str, folder: str = "windows", suite: str = SUITE) -> bytes:
    """A small style or colors part xlio makes from the values a capture measured of Excel's.

    Only what was measured: a style part's id and its ``legend`` and ``title`` entries; a
    colors part's method, id, colors and variations.
    """
    path = CAPTURES / folder / f"{suite}.tsv" if folder else CAPTURES / f"{suite}.tsv"
    kind = "style" if "/style" in part else "colors"
    lines = path.read_text(encoding="utf-8").splitlines()
    values = [(f[2], f[3]) for f in (line.split("\t") for line in lines)
              if len(f) == 4 and f[0] == case and f[1] == kind]  # fmt: skip
    if not values:
        raise KeyError(f"{case}: no {kind} part measured in {suite}")
    held = dict(values)
    root = f'<cs:{{}} xmlns:cs="{_CS}" xmlns:a="{_A}" {{}}id="{held["id"]}">'
    if kind == "colors":
        body = "".join(_element(w) for w in held["color"].split())
        for index, value in values:
            if index == "variation":
                inner = "" if value == "none" else "".join(map(_element, value.split("/")))
                body += f"<cs:variation>{inner}</cs:variation>" if inner else "<cs:variation/>"
        text = root.format("colorStyle", f'meth="{held["meth"]}" ') + body + "</cs:colorStyle>"
    else:
        body = ""
        for entry in _ENTRIES:
            if held.get(entry, "absent") != "absent":
                body += f"<cs:{entry}>{_entry_xml(held[entry])}</cs:{entry}>"
        text = root.format("chartStyle", "") + body + "</cs:chartStyle>"
    return (_HEAD + text).encode()


def _entry_xml(words: str) -> str:
    """The XML of a style entry ``_entry`` wrote."""
    children: list[tuple[str, str, str]] = []  # each child's name, attributes and color
    for word in words.split():
        key, _, value = word.partition("=")
        if key == "color":
            name, attrs, _ = children.pop()
            children.append((name, attrs, _element(value)))
        elif key == "defRPr":
            pairs = (a.partition(":")[::2] for a in value.split(",") if a)
            children.append((key, "".join(f' {k}="{v}"' for k, v in pairs), ""))
        else:
            children.append((key, f' idx="{value}"', ""))
    return "".join(f"<cs:{n}{a}>{c}</cs:{n}>" if c else f"<cs:{n}{a}/>" for n, a, c in children)


def base(suite: str = SUITE) -> bytes:
    """The data the charts are inserted over: for the series suite, rows 6 to 81 as well."""
    import xlsxwriter  # type: ignore[import-untyped]

    out = io.BytesIO()
    wb = xlsxwriter.Workbook(out, {"in_memory": True})
    sheet = wb.add_worksheet("Data")
    for r, row in enumerate(ROWS):
        for c, value in enumerate(row):
            if value is not None:
                sheet.write(r, c, value)
    if suite == SUITE:
        wb.close()
        return out.getvalue()
    if suite == "chart_kinds":
        sheet.write_row(0, 5, ["Date", "High", "Low", "Close"])
        day = wb.add_format({"num_format": "yyyy-mm-dd"})
        for k, row in enumerate(STOCK):
            sheet.write_datetime(k + 1, 5, datetime.datetime(2026, 1, 5 + k), day)
            sheet.write_row(k + 1, 6, row)
        wb.close()
        return out.getvalue()
    names = [f"S{k}" for k in range(1, SERIES + 1)]
    sheet.write_row(5, 0, ["Region", *names])
    sheet.write_row(5, 10, names)  # J6 blank: J holds the x values
    for r in range(6, 6 + ROWS_7):  # more rows than series: Excel takes the series by columns
        values = [10 * k + r for k in range(1, SERIES + 1)]
        sheet.write_row(r, 0, [f"R{r - 5}", *values])
        sheet.write_row(r, 9, [r - 5, *values])
    sheet.write_row(19, 0, ["Region", *[f"M{k}" for k in range(1, MANY + 1)]])
    for r in range(20, 20 + MANY + 1):  # more rows than series
        sheet.write_row(r, 0, [f"R{r - 19}", *[k + r for k in range(MANY)]])
    wb.close()
    return out.getvalue()


def records(data: bytes) -> list[list[str]]:
    """The package's part names, its chart, drawing and content types parts whole, and its
    style and colors parts measured."""
    out = []
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        for name in sorted(z.namelist()):
            out.append(["name", name, ""])
            if _MEASURED.fullmatch(name):
                out += measure(name, z.read(name))
            elif _RECORDED.fullmatch(name):
                out.append(["part", name, _one_line(z.read(name).decode("utf-8"))])
    return out


def _steps(suite: str = SUITE) -> dict[str, list[dict[str, object]]]:
    return {
        case: [{"op": "press_keys", "sheet": "Data", "select": cells,
                "keys": [{"key": "alt"}, "N", *keys, {"wait": 1}]}]
        for case, (cells, keys, _) in CASES.items()
        if case in SUITES[suite]
    }  # fmt: skip


def windows_write(job_id: str, out: Path, suite: str = SUITE) -> Path:
    """The Windows job's folder."""
    purpose = f"{suite}: insert a chart of each kind by the ribbon's key tips and save a copy"
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / "base.xlsx"
    path.write_bytes(base(suite))
    return apply_job.write(job_id, out, purpose, _steps(suite), path)


def windows_read(job: Path, result: Path, suite: str = SUITE) -> Path:
    """``tests/captures/windows/chart_template.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of the base (capture/chart_template.py),",
        "  selects a range and inserts a chart by the Insert tab's key tips (press_keys), and",
        "  saves an .xlsx copy",
    ]
    return apply_job.read(suite, "capture/chart_template.py", method, job, result, _steps(suite),
                          records)  # fmt: skip


def excel_part(case: str, part: str, result: Path) -> bytes:
    """A part Excel for Windows saved in a case, from the Windows job's result folder (``read``'s
    ``RESULT_DIR``; the style and colors parts are not in this repository)."""
    with zipfile.ZipFile(result / "artifacts" / f"case{TEMPLATES.index(case):02d}.saved.xlsx") as z:
        return z.read(part)


def extract(result: Path, suite: str = SUITE) -> Path:
    """Each template case's chart part as Excel for Windows saved it."""
    for k, case in enumerate(TEMPLATES if suite == SUITE else SUITES[suite]):
        with zipfile.ZipFile(result / "artifacts" / f"case{k:02d}.saved.xlsx") as z:
            names = z.namelist()
            parts = {"chart": "xl/charts/chart1.xml"}  # the style and colors parts: not shipped
            missing = [n for n in parts.values() if n not in names]
            if missing:
                raise SystemExit(f"{case}: Excel saved no {', '.join(missing)}")
            folder = DATA / case
            folder.mkdir(parents=True, exist_ok=True)
            for what, name in parts.items():
                (folder / f"{what}.xml").write_bytes(z.read(name))
    return DATA


def _run(script: str, limit: int = 120) -> str:
    done = subprocess.run(["osascript", "-e", script], capture_output=True, text=True,
                          timeout=limit, check=False)  # fmt: skip
    if done.returncode:
        raise RuntimeError(done.stderr.strip())
    return done.stdout.strip()


_TOP = 'menu "Insert" of menu bar item "Insert" of menu bar 1'
_CHART = f'menu "Chart" of menu item "Chart" of {_TOP}'


def _open(src: Path, cells: str) -> None:
    _run('tell application "Microsoft Excel"\nset display alerts to false\n'
         f"open workbook workbook file name {_quoted(str(src))}\n"
         f'select range "{cells}" of active sheet\nactivate\nend tell\ndelay 2')  # fmt: skip


def _close(src: Path, *more: Path) -> None:
    lines = "".join(f"if exists workbook {_quoted(p.name)} then close workbook {_quoted(p.name)} "
                    "saving no\n" for p in (src, *more))  # fmt: skip
    _run(
        'tell application "System Events" to key code 53\n'  # Escape, any menu left open
        f'tell application "Microsoft Excel"\n{lines}set display alerts to true\nend tell'
    )


def _charts() -> int:
    return int(_run('tell application "Microsoft Excel" to get count of chart objects of '
                    "active sheet") or "0")  # fmt: skip


def mac(suite: str = SUITE) -> Path:
    """The Mac capture: ``tests/captures/chart_template.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, case in enumerate(SUITES[suite]):
        cells, _, item = CASES[case]
        src = CONTAINER / f"xlio_{suite}_in{k}.xlsx"
        out = CONTAINER / f"xlio_{suite}_out{k}.xlsx"
        src.write_bytes(base(suite))
        out.unlink(missing_ok=True)
        try:
            _open(src, cells)
            _run('tell application "System Events" to tell process "Microsoft Excel"\n'
                 f"click menu item {_quoted(item)} of {_CHART}\nend tell\ndelay 2")  # fmt: skip
            route = "menu"
            if not _charts():  # a gallery: its first item
                _run('tell application "System Events" to key code 36\ndelay 2')
                route = "menu, Return"
            if case in _MAC_AFTER:
                _run('tell application "Microsoft Excel"\nset c to chart of chart object 1 of '
                     f"active sheet\n{_MAC_AFTER[case]}end tell\ndelay 1")  # fmt: skip
                route += ", " + _MAC_AFTER[case].strip()
            _run(
                'tell application "Microsoft Excel" to save workbook as active workbook '
                f"filename {_quoted(str(out))} file format workbook normal file format"
            )
            lines.append("\t".join([case, "route", "", route]))
            lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
        except RuntimeError as e:
            lines.append("\t".join([case, "refused", "", _one_line(str(e))[:300]]))
        finally:
            _close(src, out)
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
    method = (
        "the base (capture/chart_template.py) opened, a range selected and a chart inserted by "
        "the menu bar's Insert > Chart through System Events, its gallery's first item by Return "
        "where it opens one, and an .xlsx copy saved"
    )
    head = [f"# suite: {suite} (capture/chart_template.py mac); "
            f"Excel {excel_version()} for Mac, en_US",
            edition_line(), f"# captured: {datetime.date.today()}; method: {method}",
            "case\tkind\tindex\txml"]  # fmt: skip
    path = CAPTURES / f"{suite}.tsv"
    write_capture(path, head + lines)
    return path


def menus(out: Path) -> Path:
    """The Insert > Chart menu's items and its submenus', as Excel for Mac shows them."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    src = CONTAINER / f"xlio_{SUITE}_menus.xlsx"
    src.write_bytes(base())
    found: dict[str, list[str]] = {}
    try:
        _open(src, "A1:B4")
        found["Insert"] = [i.strip() for i in _run(
            'tell application "System Events" to tell process "Microsoft Excel"\n'
            f"get name of every menu item of {_TOP}\nend tell").split(",")]  # fmt: skip
        try:
            listing = _run('tell application "System Events" to tell process "Microsoft Excel"\n'
                           f"get name of every menu item of {_CHART}\nend tell")  # fmt: skip
        except RuntimeError as e:
            found["Chart (error)"] = [str(e)]
            listing = ""
        for item in [i.strip() for i in listing.split(",") if i.strip()]:
            try:
                found[item] = [s.strip() for s in _run(
                    'tell application "System Events" to tell process "Microsoft Excel"\n'
                    f'get name of every menu item of menu 1 of menu item {_quoted(item)} of '
                    f"{_CHART}\nend tell").split(",")]  # fmt: skip
            except RuntimeError:
                found[item] = []
    finally:
        _close(src)
        src.unlink(missing_ok=True)
    out.parent.mkdir(parents=True, exist_ok=True)
    out.write_text(json.dumps(found, indent=1) + "\n")
    return out


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "extract": (extract, ["result:path"], "write the templates' data from the result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "series_write": (lambda j, o: windows_write(j, o, f"{SUITE}_series"),
                         ["job_id", "out:path"], "the seven-series suite's Windows job"),
        "series_read": (lambda j, r: windows_read(j, r, f"{SUITE}_series"),
                        ["job:path", "result:path"], "read the seven-series suite's result"),
        "series_mac": (lambda: mac(f"{SUITE}_series"), [], "the seven-series suite on the Mac"),
        "kinds_write": (lambda j, o: windows_write(j, o, "chart_kinds"), ["job_id", "out:path"],
                        "the other kinds' Windows job"),
        "kinds_read": (lambda j, r: windows_read(j, r, "chart_kinds"),
                       ["job:path", "result:path"], "read the other kinds' result"),
        "kinds_extract": (lambda r: extract(r, "chart_kinds"), ["result:path"],
                          "write the other kinds' templates from the result"),
        "kinds_mac": (lambda: mac("chart_kinds"), [], "the other kinds on the Mac"),
        "menus": (menus, ["out:path"], "list Excel for Mac's Insert > Chart menus"),
    })  # fmt: skip
