"""The same workbook saved by Excel as ``.xlsx`` and as ``.xlsb``, in one session.

    uv run python -m capture.binary_twins build OUT_DIR   # the sources only, without Excel
    uv run python -m capture.binary_twins mac             # binary.tar.xz, binary_twins.tsv
    uv run python -m capture.binary_twins pivots          # the same of binary_pivots

XlsxWriter builds each source (``SOURCES``); Excel for Mac opens it and saves it in both formats
(``save_twins.applescript``), so that what the two hold is one workbook, and reading the
``.xlsb`` can be held to reading the ``.xlsx``. A source Excel would repair fails to open with
alerts off, and is recorded so; of ``references`` and ``names`` the formulas refused are found by
halves, recorded and left out. Kept: both files, without the folder they were saved in and with
their accounts anonymous (``fixtures.strip``), and per source the outcome and each file's SHA-256.

- ``cells``: every kind of cell, numbers and texts at their edges, rich text, number formats,
  fonts, merged ranges, hidden sheets, 1900 dates.
- ``functions``: every worksheet function a formula calls by number, once, with the fewest
  arguments it takes; those of a fixed count are the ones whose count the format leaves out.
- ``sheets``: sheet names that need quotes in a formula and names that do not.
- ``references``: references to several sheets, whole rows and columns, unions, intersections,
  spaces and line breaks, constants of every kind.
- ``constants``: numbers in formulas, at every power of ten around where an exponent begins.
- ``names``: names of the workbook and of a sheet, one shadowing the other, used from both; relative
  names, print areas and titles, a filter.
- ``arrays``: array formulas, dynamic arrays and what they spill, one blocked, ``LET`` and
  ``LAMBDA``, and a formula filled down past two blocks of 64 rows.
- ``tables``: references to tables, by column, by part and by this row, from inside and outside.
- ``settings``: 1904 dates, manual calculation.
- ``styles``: a styles part written by hand, a cell in each format: every fill pattern and gradient,
  every line of a border and its diagonals, every alignment and protection, colors by value, theme
  and palette, tinted and not, named styles built in, changed and new, differential formats that
  conditional formats use, table styles.
- ``palette``: a workbook with colors of its own in the palette, and recently used ones.
- ``words``: sheets named ``true`` and ``False``, in formulas.
- ``what_if``: data tables.
- ``sizes``, ``views``, ``windows``, ``printing``, ``protection``, ``locked``, ``charts``: a sheet's
  layout and the workbook's windows and protection (``capture/twin_layouts.py``).
- ``formats``, ``formats_2010``, ``validation``, ``links``: conditional formats, data validation and
  hyperlinks (``capture/twin_rules.py``).
- ``filters``, the tables, ``linked``, ``drawn``, ``settings_more``, and nine workbooks Excel
  saved: what stands beside the cells (``capture/twin_objects.py``).
"""

from __future__ import annotations

import datetime
import hashlib
import re
import subprocess
import zipfile
from collections.abc import Callable, Mapping, Sequence
from pathlib import Path
from typing import Any

from capture import archives, cli, twin_layouts, twin_objects, twin_pivots, twin_rules
from capture.chart_theme_version import regional_settings
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.fixtures import strip
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version
from capture.twin_layouts import rewrite

SUITE = "binary_twins"
PIVOT_SUITE = "binary_pivots"
FILES = CAPTURES.parent / "files" / "binary"
PIVOT_FILES = CAPTURES.parent / "files" / "binary_pivots"
KINDS = ("xlsx", "xlsb")

NUMBERS = [0, 1, -1, 42, 0.5, -2.25, 3.14159265358979, 1e20, 1e-10, 1e300, 1e-300, 123456789, 2**29,
           2**29 - 1, -(2**29), -(2**29) - 1, 2**53, 0.1 + 0.2, 1 / 3, 12.34, 0.01, 99999.99,
           5e-324]  # fmt: skip
FORMATS = ["General", "0", "0.00", "#,##0.00", "0%", "0.00E+00", "yyyy-mm-dd", "d-mmm-yy h:mm",
           "[Red]0.0;[Blue]-0.0", '"$"#,##0.00_);("$"#,##0.00)', "@", "# ?/?", "[h]:mm:ss",
           "000-00-0000", '0.0 "a&b<c>"']  # fmt: skip
TEXTS = ["plain", " around ", "é ü ñ", "日本語", "emoji \U0001f600", "line\nbreak", "tab\there",
         "x" * 300, "'apostrophe", 'quote " and &', "<tag>&amp;", "_x0041_", "=1+1", "1e5", "TRUE",
         "#N/A"]  # fmt: skip
FONTS: list[dict[str, Any]] = [
    {"bold": True, "italic": True, "font_name": "Arial", "font_size": 14, "font_color": "#FF0000"},
    {"underline": 1}, {"underline": 2}, {"underline": 33}, {"underline": 34},
    {"font_strikeout": True, "font_script": 1}, {"font_script": 2, "font_size": 8.5},
    {"font_name": "Times New Roman", "font_family": 1, "font_outline": True, "font_shadow": True},
    {"quote_prefix": True},
]  # fmt: skip

LEAST = {
    "ACCRINT": 6, "ACCRINTM": 4, "ADDRESS": 2, "AMORDEGRC": 6, "AMORLINC": 6, "AVERAGEIF": 2,
    "AVERAGEIFS": 3, "BETADIST": 3, "BETAINV": 3, "CHOOSE": 2, "COMPLEX": 2, "COUNTIFS": 2,
    "COUPDAYBS": 3, "COUPDAYS": 3, "COUPDAYSNC": 3, "COUPNCD": 3, "COUPNUM": 3, "COUPPCD": 3,
    "DAYS360": 2, "DB": 4, "DDB": 4, "DISC": 4, "DURATION": 5, "FIND": 2, "FINDB": 2, "FV": 3,
    "GETPIVOTDATA": 2, "HLOOKUP": 3, "IF": 2, "INDEX": 2, "INTRATE": 4, "IPMT": 4, "LOOKUP": 2,
    "MATCH": 2, "MDURATION": 5, "NETWORKDAYS": 2, "NPER": 3, "NPV": 2, "ODDFPRICE": 8,
    "ODDFYIELD": 8, "ODDLPRICE": 7, "ODDLYIELD": 7, "OFFSET": 3, "PERCENTRANK": 2, "PMT": 3,
    "PPMT": 4, "PRICE": 6, "PRICEDISC": 4, "PRICEMAT": 5, "PROB": 3, "PV": 3, "RANK": 2, "RATE":
    3, "RECEIVED": 4, "SEARCH": 2, "SEARCHB": 2, "SUBSTITUTE": 3, "SUBTOTAL": 2, "SUMIF": 2,
    "SUMIFS": 3, "VDB": 5, "VLOOKUP": 3, "WORKDAY": 2, "XIRR": 2, "YEARFRAC": 2, "YIELD": 6,
    "YIELDDISC": 4, "YIELDMAT": 5, "ZTEST": 2,
}  # fmt: skip
"""The fewest arguments of the functions that take any number of them, where more than one."""
LEFT_OUT = ("CUBE", "RTD", "WEBSERVICE")  # these reach for a server
CHANGING = ("RAND", "NOW", "TODAY", "RANDBETWEEN", "INFO", "CELL")
"""Functions whose value is not the same twice: the formula says only whether it is a number."""

SHEETS = ["Data", "Other sheet", "O'Neil", "1st", "A1", "R2C3", "Tab-x", "Ünïcode", "_under", "a.b",
          "TRUE", "FALSE", "日本", "C", "XFE1"]  # fmt: skip
FORMULAS = [
    "A1+A2", "A1-A2*A3/A4^A5", "-A1^2", "+A1", "A1%", "(A1+A2)*A3", "((A1))", "A1&\"x\"\"y\"",
    "A1=A2", "A1<>A2", "A1<=A2", "A1>=A2", "A1<A2", "A1>A2", "$A$1+$A2+A$3", "SUM(A:A)",
    "SUM($A:$C)", "SUM(A:$C)", "SUM(20:21)", "SUM($20:21)", "SUM(1:1048576)", "SUM(A1:A1048576)",
    "SUM(A1:XFD1)", "SUM((A1:A3,B1:B3))", "SUM(A1:B3 B1:C3)", "SUM(A1:A2:B3)", "XFD1048576",
    "A1 + A2", " A1", "SUM( A1 , A2 )", "( A1 )", "SUM(A1,\nA2)", "IF(A1>1,\"y\",\"n\")",
    "IF(A1,)", "IF(A1,,2)", "CHOOSE(2,A1,A2,A3)", "IFERROR(1/0,\"div\")", "#REF!", "#N/A",
    "#DIV/0!", "#REF!+A1", "TRUE", "FALSE", "TRUE()", "0.1", "1E+20", "1E+15", "123456789012345",
    "0.0001", "0.00001", "1.5E-10", "65535", "65536", "9.99999999999999E+307", "2.5%", "\"\"",
    "MAX(-1,{1,2;3,4})", "SUM({1.5,-2})", "{\"a\",TRUE,#N/A}",
    "COUNTA({\"a\",TRUE,#N/A})", "INDEX(A1:B3,2,1):B3",
    "SUM(OFFSET(A1,0,0):B2)",
    "SUM('Data:Other sheet'!A1)", "SUM('TRUE:C'!A1)",
    "SUM('_under:a.b'!A1:B2)", "'Other sheet'!A:A", "_xlfn.CONCAT(A1,A2)", "ROW()",
    "COLUMNS(A1:C1)", "SUM('FALSE'!A1:B2)", "#REF!A1", "SUM(#REF!$A$1:$B$2)", "Data!#REF!",
    "NOSUCHFUNCTION(A1,2)",
]  # fmt: skip
CONSTANTS = [
    *(f"{m}E{p}" for m in ("1", "-1", "1.5", "1.23456789012345", "9.99999999999999")
      for p in (*range(-32, -3), *range(12, 33), 100, -100)),
    "SUM({1E+20,0.00001,1E+25,1E-25})",
]  # fmt: skip
NAMES = [
    ("Rate", "=Data!$A$2"), ("Block", "=Data!$A$1:$B$3"), ("Twice", "=Data!$A$2*2"),
    ("Shadow", "=Data!$A$1"), ("Data!Shadow", "=Data!$A$3"), ("Const", "=3.5"),
    ("'Other sheet'!Shadow", "='Other sheet'!$B$2"), ("Left", "=Data!XFD1"),
    ("Below", "=Data!A2"), ("'Other sheet'!OnlyThere", "='Other sheet'!$A$1:$A$2"),
]  # fmt: skip
NAMED = ["Rate*2", "SUM(Block)", "Twice", "Shadow", "'Other sheet'!Shadow", "Data!Shadow",
         "SUM('Other sheet'!OnlyThere)", "Left", "Below", "Const",
         "[0]!Shadow", "[0]!Rate"]  # fmt: skip
MODERN = [
    "_xlfn.SEQUENCE(3)", "_xlfn._xlws.SORT(A1:A5)", "_xlfn._xlws.FILTER(A1:A5,A1:A5>2)",
    "_xlfn._xlws.FILTER(A1:A5,A1:A5>99)", "_xlfn.UNIQUE(A1:A5)", "_xlfn.XLOOKUP(3,A1:A5,B1:B5)",
    "_xlfn.LET(_xlpm.x,A1,_xlpm.x*2)",
    "_xlfn.LAMBDA(_xlpm.a,_xlpm.b,_xlpm.a+_xlpm.b)(1,2)",
    "_xlfn.MAP(A1:A3,_xlfn.LAMBDA(_xlpm.v,_xlpm.v+1))", "_xlfn.TEXTJOIN(\",\",TRUE,A1:A5)",
    "SUM(_xlfn.ANCHORARRAY(D1))", "A1:A3*2", "_xlfn.IFS(A1>0,1,TRUE,2)",
]  # fmt: skip


def _book(path: Path, **options: Any) -> Any:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path), options or None)
    wb.set_properties({"created": datetime.datetime(2026, 1, 1)})
    return wb


def _grid(ws: Any, rows: int = 5, columns: int = 3) -> None:
    for r in range(rows):
        for c in range(columns):
            ws.write_number(r, c, r + 1 + 10 * c)


def cells(path: Path) -> None:
    wb = _book(path)
    ws = wb.add_worksheet("Data")
    for r, value in enumerate(NUMBERS):
        ws.write_number(r, 0, value)
    for r, code in enumerate(FORMATS):
        ws.write_number(r, 1, 46000.75, wb.add_format({"num_format": code}))
        ws.write_number(r, 2, -1234.5, wb.add_format({"num_format": code, "bold": True}))
    for r, value in enumerate(TEXTS):
        ws.write_string(r, 3, value)
    for r, font in enumerate(FONTS):
        ws.write_string(r, 4, "look", wb.add_format(font))
        ws.write_blank(r, 5, None, wb.add_format({**font, "num_format": "0.0"}))
    ws.write_boolean(0, 6, True)
    ws.write_boolean(1, 6, False)
    bold, blue = wb.add_format({"bold": True}), wb.add_format({"font_color": "#0000FF"})
    ws.write_rich_string(2, 6, "plain ", bold, "bold", " then ", blue, "blue \U0001f600!")
    ws.write_rich_string(3, 6, bold, "first", " then plain")
    for r, text in enumerate(
        ("1/2", "TRUE", '"text"', '""', "1/0", "NA()", '" a "', "A1&CHAR(10)")
    ):
        ws.write_formula(r, 7, "=" + text)
    ws.merge_range("J2:K3", "merged")
    ws.merge_range("J5:J9", 5)
    for name, hide in (("Hidden", "hide"), ("Deep", "very_hidden"), ("Empty", None)):
        other = wb.add_worksheet(name)
        if hide:
            other.write_string(0, 0, name)
            getattr(other, hide)()
    wb.close()


def functions(path: Path) -> None:
    from openpyxl.utils import FORMULAE

    from xlio._binary._functions import ARGUMENTS, FUNCTIONS

    wb = _book(path)
    ws = wb.add_worksheet("Data")
    _grid(ws)
    row = 0
    for number, name in FUNCTIONS.items():
        if name not in FORMULAE or name.startswith(LEFT_OUT):
            continue
        count = ARGUMENTS.get(number, LEAST.get(name, 1))
        call = f"{name}({','.join(['A1', 'A2', 'A3'][k % 3] for k in range(count))})"
        ws.write_formula(row, 5, f"=ISNUMBER({call})" if name in CHANGING else "=" + call)
        row += 1
    wb.close()


def _sheets(path: Path) -> Any:
    """A workbook of a sheet by each name, each with numbers."""
    wb = _book(path)
    for name in SHEETS:
        _grid(wb.add_worksheet(name))
    return wb


def sheets(path: Path) -> None:
    wb = _sheets(path)
    for ws, before in zip(wb.worksheets(), [SHEETS[-1], *SHEETS], strict=False):
        ws.write_formula(0, 4, "='" + before.replace("'", "''") + "'!$A$1+Data!A2")
    wb.close()


def references(path: Path, formulas: Sequence[str] = FORMULAS) -> None:
    wb = _sheets(path)
    data = wb.get_worksheet_by_name("Data")
    for r, text in enumerate(formulas):
        data.write_formula(r, 6, "=" + text)
    wb.close()


def constants(path: Path) -> None:
    wb = _book(path)
    ws = wb.add_worksheet("Data")
    for r, text in enumerate(CONSTANTS):
        ws.write_formula(r, 0, "=" + text)
    wb.close()


def names(path: Path, formulas: Sequence[str] = NAMED) -> None:
    wb = _sheets(path)
    data = wb.get_worksheet_by_name("Data")
    for name, text in NAMES:
        wb.define_name(name, text)
    for r, text in enumerate(formulas):
        data.write_formula(r, 6, "=" + text)
        wb.get_worksheet_by_name("Other sheet").write_formula(r, 6, "=" + text)
    data.print_area("A1:C5")
    data.repeat_rows(0, 1)
    data.repeat_columns("A:B")
    data.autofilter("A1:C5")
    wb.close()


def arrays(path: Path) -> None:
    wb = _book(path)
    ws = wb.add_worksheet("Data")
    _grid(ws)
    for k, text in enumerate(MODERN):
        ws.write_dynamic_array_formula(0, 3 + 2 * k, 0, 3 + 2 * k, "=" + text)
    ws.write_dynamic_array_formula("A20:A20", "=_xlfn.SEQUENCE(3)")
    ws.write_string("A21", "in the way")
    ws.write_array_formula("B20:B22", "{=A1:A3*2}")
    ws.write_array_formula("C20:C20", "{=SUM(A1:A3*B1:B3)}")
    ws.write_formula("A25", "=_xlfn.SINGLE(A1:A5)")
    down = wb.add_worksheet("Down")
    for r in range(150):
        down.write_number(r, 0, r)
        down.write_formula(r, 1, f"=A{r + 1}*2+$A$1+Data!$A$1")
        down.write_formula(r, 2, f"=SUM(A$1:A{r + 1})")
        down.write_formula(r, 3, f'=IF(A{r + 1}>75,"high",ROW())')
    wb.close()


def tables(path: Path) -> None:
    wb = _book(path)
    ws = wb.add_worksheet("Data")
    names = ["Key", "It's [#1]", "Two words", "Sum"]
    for r in range(1, 4):
        ws.write_row(r, 1, [f"k{r}", r, r * 10])
    ws.add_table("B1:E5", {
        "name": "Sales", "total_row": True,
        "columns": [{"header": names[0], "total_string": "All"}, {"header": names[1]},
                    {"header": names[2], "total_function": "sum"},
                    {"header": names[3], "formula": "=[@[Two words]]*2"}],
    })  # fmt: skip
    for r, text in enumerate((
        "SUM(Sales)", "SUM(Sales[])", "SUM(Sales[Two words])", "SUM(Sales[[Two words]:[Sum]])",
        "Sales[[#Headers],[Key]]", "Sales[[#Totals],[Two words]]", "ROWS(Sales[#All])",
        "COLUMNS(Sales[#Headers])", "ROWS(Sales[#Data])", "ROWS(Sales[[#Headers],[#Data]])",
        "ROWS(Sales[[#Data],[#Totals],[Sum]])", "SUM(Sales[It's '['#1']])".replace("It's", "It''s"),
        "COUNTA(Sales[[#All],[Key]:[Two words]])", "SUM( Sales[ [#All], [Sum] ] )",
    )):  # fmt: skip
        ws.write_formula(r, 7, "=" + text)
    ws.write_formula("H20", "=1")
    wb.close()


def words(path: Path) -> None:
    """Sheets named as the logical values are, in other cases than ``sheets`` has them."""
    wb = _book(path)
    for name in ("Data", "true", "False"):
        _grid(wb.add_worksheet(name))
    data = wb.get_worksheet_by_name("Data")
    for r, text in enumerate(("'true'!A1", "'False'!A1", "SUM('true:False'!A1)")):
        data.write_formula(r, 4, "=" + text)
    wb.close()


def what_if(path: Path) -> None:
    """Data tables: by a row, by a column, by both, and one whose input is deleted."""
    wb = _book(path)
    _grid(wb.add_worksheet("Data"), 20, 9)
    wb.close()
    tables = {
        "B3": 'ref="B3:D3" dt2D="0" dtr="1" r1="A1"', "B6": 'ref="B6:B9" dt2D="0" dtr="0" r1="A2"',
        "B12": 'ref="B12:D14" dt2D="1" dtr="1" r1="A1" r2="A2"',
        "B17": 'ref="B17:B18" dt2D="0" dtr="0" del1="1" r1="A1"',
    }  # fmt: skip

    def put(text: str) -> str:
        for cell, table in tables.items():
            text = text.replace(f'<c r="{cell}">', f'<c r="{cell}"><f t="dataTable" {table}/>')
        return text

    rewrite(path, {"xl/worksheets/sheet1.xml": put})


def settings(path: Path) -> None:
    wb = _book(path, date_1904=True)
    ws = wb.add_worksheet("Data")
    ws.write_datetime(
        0, 0, datetime.datetime(2026, 1, 1), wb.add_format({"num_format": "d/m/yyyy"})
    )
    ws.write_number(1, 0, 7)
    wb.set_calc_mode("manual")
    wb.close()


_MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
PATTERNS = ["none", "gray125", "solid", "mediumGray", "darkGray", "lightGray", "darkHorizontal",
            "darkVertical", "darkDown", "darkUp", "darkGrid", "darkTrellis", "lightHorizontal",
            "lightVertical", "lightDown", "lightUp", "lightGrid", "lightTrellis",
            "gray0625"]  # fmt: skip
LINES = ["thin", "medium", "dashed", "dotted", "thick", "double", "hair", "mediumDashed", "dashDot",
         "mediumDashDot", "dashDotDot", "mediumDashDotDot", "slantDashDot"]  # fmt: skip
COLORS = ['rgb="FFFF0000"', 'rgb="FF00B050"', 'theme="4"', 'theme="4" tint="0.39997558519241921"',
          'theme="9" tint="-0.499984740745262"', 'theme="0" tint="-0.14999847407452621"',
          'indexed="10"', 'indexed="40"', 'indexed="64"', 'indexed="65"', 'auto="1"',
          'rgb="FF123456" tint="0.25"', 'indexed="12" tint="-0.5"']  # fmt: skip
ALIGNMENTS = [
    *(f'horizontal="{h}"' for h in ("general", "left", "center", "right", "fill", "justify",
                                    "centerContinuous", "distributed")),
    *(f'vertical="{v}"' for v in ("top", "center", "bottom", "justify", "distributed")),
    *(f'textRotation="{r}"' for r in (45, 90, 91, 135, 180, 255)),
    'horizontal="left" indent="3"', 'horizontal="right" vertical="top" indent="15"',
    'wrapText="1"', 'shrinkToFit="1"', 'horizontal="distributed" justifyLastLine="1"',
    'readingOrder="1"', 'readingOrder="2"', 'horizontal="center" vertical="center" wrapText="1"',
]  # fmt: skip
DXFS = [
    '<font><b/><i val="0"/><color rgb="FF9C0006"/></font><fill><patternFill>'
    '<bgColor rgb="FFFFC7CE"/></patternFill></fill>',
    "<font><b val=\"0\"/><i/><strike/><u/><color theme=\"5\" tint=\"0.39997558519241921\"/></font>",
    '<font><u val="double"/><strike val="0"/></font><numFmt numFmtId="170" '
    'formatCode="0.0&quot;x&quot;"/>',
    '<numFmt numFmtId="14" formatCode="m/d/yyyy"/>',
    '<fill><patternFill patternType="lightUp"><fgColor theme="7"/><bgColor indexed="13"/>'
    "</patternFill></fill>",
    '<fill><gradientFill degree="90"><stop position="0"><color theme="0"/></stop><stop '
    'position="1">'
    '<color theme="4"/></stop></gradientFill></fill>',
    '<border><left style="thin"><color rgb="FFFF0000"/></left><right style="dotted"><color '
    'auto="1"/>'
    '</right><top style="hair"><color theme="6"/></top><bottom style="dashed"><color indexed="12"/>'
    "</bottom></border>",
    '<font><color auto="1"/></font><border><top/><bottom/></border>',
]  # fmt: skip
TABLE_DXFS = [
    '<font><b/><color theme="0"/></font><fill><patternFill patternType="solid"><fgColor theme="4"/>'
    '<bgColor theme="4"/></patternFill></fill>',
    '<border><left style="medium"><color theme="4"/></left><right style="medium"><color theme="4"/>'
    '</right><top style="medium"><color theme="4"/></top><bottom style="medium"><color theme="4"/>'
    '</bottom><vertical style="thin"><color theme="4"/></vertical><horizontal style="thin">'
    '<color theme="4" tint="0.79998168889431442"/></horizontal></border>',
    '<fill><patternFill patternType="solid"><fgColor theme="4" tint="0.79998168889431442"/>'
    '<bgColor theme="4" tint="0.79998168889431442"/></patternFill></fill>',
]  # fmt: skip


def _styled(path: Path, style_sheet: str, formats: int, extra: str = "") -> None:
    """A workbook of one sheet with a cell in each format, its styles part ``style_sheet``."""
    wb = _book(path)
    ws = wb.add_worksheet("Data")
    ws.write_number(0, 0, 1)
    wb.close()
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    rows = "".join(
        f'<row r="{k + 1}"><c r="A{k + 1}" s="{k}"><v>{k}</v></c><c r="B{k + 1}" s="{k}"/></row>'
        for k in range(formats)
    )
    body = parts["xl/worksheets/sheet1.xml"].decode()
    body = re.sub(r"<dimension[^>]*/>", "", body)
    body = re.sub(r"<sheetData>.*</sheetData>", f"<sheetData>{rows}</sheetData>{extra}", body)
    parts["xl/worksheets/sheet1.xml"] = body.encode()
    parts["xl/styles.xml"] = style_sheet.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def _list(name: str, items: list[str]) -> str:
    return f'<{name} count="{len(items)}">{"".join(items)}</{name}>'


def _color(name: str, k: int) -> str:
    return f"<{name} {COLORS[k % len(COLORS)]}/>"


_TABLE_PARTS = ("wholeTable", "headerRow", "totalRow", "firstColumn", "lastColumn",
                "firstRowStripe", "secondRowStripe", "firstColumnStripe", "secondColumnStripe",
                "firstHeaderCell", "lastHeaderCell", "firstTotalCell",
                "lastTotalCell")  # fmt: skip
_PIVOT_PARTS = ("wholeTable", "headerRow", "totalRow", "firstColumn", "lastColumn",
                "firstSubtotalColumn", "secondSubtotalColumn", "thirdSubtotalColumn",
                "firstSubtotalRow", "secondSubtotalRow", "thirdSubtotalRow", "blankRow",
                "firstColumnSubheading", "secondColumnSubheading", "thirdColumnSubheading",
                "firstRowSubheading", "secondRowSubheading", "thirdRowSubheading",
                "pageFieldLabels", "pageFieldValues")  # fmt: skip


def _every_element(name: str, other: str, parts: Sequence[str], look: int) -> str:
    """A table style, or a pivot table style, with each of its elements."""
    held = "".join(f'<tableStyleElement type="{p}" dxfId="{look}"/>' for p in parts)
    return f'<tableStyle name="{name}" {other}="0" count="{len(parts)}">{held}</tableStyle>'


def styles(path: Path) -> None:
    calibri = '<name val="Calibri"/><family val="2"/>'
    fonts = [f'<font><sz val="11"/><color theme="1"/>{calibri}<scheme val="minor"/></font>']
    fonts += [
        f'<font><sz val="{9 + k / 2}"/><color {c}/>{calibri}</font>' for k, c in enumerate(COLORS)
    ]
    fills = [f'<fill><patternFill patternType="{p}"/></fill>' for p in PATTERNS]
    fills += [f'<fill>'
              f'<patternFill patternType="{p}">{_color("fgColor", k)}{_color("bgColor", k + 3)}'
              "</patternFill></fill>" for k, p in enumerate(PATTERNS[2:])]  # fmt: skip
    fills += [f'<fill><patternFill patternType="solid"><fgColor {c}/><bgColor indexed="64"/>'
              "</patternFill></fill>" for c in COLORS]  # fmt: skip
    fills += [f"<fill><gradientFill{how}>" + "".join(
        f'<stop position="{at}"><color {c}/></stop>' for at, c in stops) + "</gradientFill></fill>"
        for how, stops in (
            (' degree="45"', [(0, 'theme="0"'), (1, 'theme="4"')]),
            ("", [(0, 'rgb="FFFF0000"'), (1, 'rgb="FF0000FF"')]),
            (' degree="90"', [(0, 'theme="0"'), (0.5, COLORS[3]), (1, 'theme="0"')]),
            (' type="path" left="0.5" right="0.5" top="0.5" bottom="0.5"',
             [(0, 'theme="0"'), (1, 'theme="5"')]),
            (' type="path" left="1" right="1"', [(0, 'theme="0"'), (1, 'theme="6"')]),
            (' type="path"', [(0, 'theme="0"'), (1, 'theme="7"')]),
        )]  # fmt: skip
    borders = ["<border><left/><right/><top/><bottom/><diagonal/></border>"]
    for k, line in enumerate(LINES):
        borders.append(
            f'<border><left style="{line}">{_color("color", k)}</left><right/><top style="thin">'
            f'{_color("color", k + 1)}</top><bottom style="{line}"><color auto="1"/></bottom>'
            "<diagonal/></border>"
        )
    borders += [f'<border {how}><left/><right style="thin"><color indexed="64"/></right><top/>'
                f'<bottom/>'
                '<diagonal style="thin"><color theme="5"/></diagonal></border>'
                for how in ('diagonalUp="1"', 'diagonalDown="1"',
                            'diagonalUp="1" diagonalDown="1"')]  # fmt: skip
    own = [
        '<xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>',
        '<xf numFmtId="0" fontId="2" fillId="21" borderId="0" applyNumberFormat="0" '
        'applyBorder="0" '
        'applyAlignment="0" applyProtection="0"/>',
        '<xf numFmtId="9" fontId="0" fillId="0" borderId="0" applyFont="0" applyFill="0" '
        'applyBorder="0" applyAlignment="0" applyProtection="0"/>',
        '<xf numFmtId="4" fontId="3" fillId="22" borderId="2"><alignment horizontal="center" '
        'textRotation="30"/><protection locked="0"/></xf>',
        '<xf numFmtId="0" fontId="4" fillId="0" borderId="0" applyNumberFormat="0" applyFill="0" '
        'applyBorder="0" applyAlignment="0" applyProtection="0"/>',
        '<xf numFmtId="0" fontId="5" fillId="23" borderId="0" applyNumberFormat="0"/>',
    ]  # fmt: skip
    named = [
        '<cellStyle name="Normal" xfId="0" builtinId="0"/>',
        '<cellStyle name="Good" xfId="1" builtinId="26"/>',
        '<cellStyle name="Percent" xfId="2" builtinId="5"/>',
        '<cellStyle name="Mine &amp; yours" xfId="3"/>',
        '<cellStyle name="RowLevel_2" xfId="4" builtinId="1" iLevel="1"/>',
        '<cellStyle name="Bad" xfId="5" builtinId="27" customBuiltin="1"/>',
    ]
    cells = ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>']
    cells += [f'<xf numFmtId="0" fontId="{k}" fillId="0" borderId="0" xfId="0" applyFont="1"/>'
              for k in range(1, len(fonts))]  # fmt: skip
    cells += [f'<xf numFmtId="0" fontId="0" fillId="{k}" borderId="0" xfId="0" applyFill="1"/>'
              for k in range(1, len(fills))]  # fmt: skip
    cells += [f'<xf numFmtId="0" fontId="0" fillId="0" borderId="{k}" xfId="0" applyBorder="1"/>'
              for k in range(1, len(borders))]  # fmt: skip
    cells += ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1">'
              f"<alignment {a}/></xf>" for a in ALIGNMENTS]  # fmt: skip
    cells += ['<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyProtection="1">'
              f"<protection {p}/></xf>" for p in ('locked="0"', 'hidden="1"',
                                                  'locked="0" hidden="1"')]  # fmt: skip
    cells += [
        '<xf numFmtId="0" fontId="2" fillId="21" borderId="0" xfId="1"/>',
        '<xf numFmtId="9" fontId="0" fillId="0" borderId="0" xfId="2" applyFont="1"/>',
        '<xf numFmtId="4" fontId="3" fillId="22" borderId="2" xfId="3"><alignment horizontal='
        '"center" textRotation="30"/><protection locked="0"/></xf>',
        '<xf numFmtId="0" fontId="4" fillId="0" borderId="0" xfId="4"/>',
        '<xf numFmtId="0" fontId="5" fillId="23" borderId="0" xfId="5"/>',
        '<xf numFmtId="164" fontId="1" fillId="25" borderId="3" xfId="0" quotePrefix="1" '
        'applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>',
    ]
    dxfs = [f"<dxf>{d}</dxf>" for d in (*DXFS, *TABLE_DXFS)]
    n = len(DXFS)
    tables = (
        '<tableStyles count="4" defaultTableStyle="Mine" defaultPivotStyle="PivotStyleLight16">'
        '<tableStyle name="Mine" pivot="0" count="5">'
        f'<tableStyleElement type="wholeTable" dxfId="{n + 1}"/>'
        f'<tableStyleElement type="headerRow" dxfId="{n}"/>'
        f'<tableStyleElement type="lastColumn" dxfId="{n + 2}"/>'
        f'<tableStyleElement type="firstRowStripe" size="2" dxfId="{n + 2}"/>'
        '<tableStyleElement type="secondRowStripe" size="3"/></tableStyle>'
        '<tableStyle name="Pivots" table="0" count="4">'
        f'<tableStyleElement type="headerRow" dxfId="{n}"/>'
        f'<tableStyleElement type="firstSubtotalRow" dxfId="{n + 2}"/>'
        f'<tableStyleElement type="blankRow" dxfId="{n + 2}"/>'
        f'<tableStyleElement type="pageFieldValues" dxfId="{n + 2}"/></tableStyle>'
        + _every_element("Every table", "pivot", _TABLE_PARTS, n + 2)
        + _every_element("Every pivot", "table", _PIVOT_PARTS, n + 2)
        + "</tableStyles>"
    )
    rules = "".join(
        f'<conditionalFormatting sqref="A{k + 1}"><cfRule type="cellIs" dxfId="{k}" '
        f'priority="{k + 1}" operator="greaterThan"><formula>{k}</formula></cfRule>'
        "</conditionalFormatting>"
        for k in range(n)
    )
    sheet = "".join((
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="{_MAIN}">',
        '<numFmts count="1"><numFmt numFmtId="164" formatCode="0.0;[Red]\\-0.0"/></numFmts>',
        _list("fonts", fonts), _list("fills", fills), _list("borders", borders),
        _list("cellStyleXfs", own), _list("cellXfs", cells), _list("cellStyles", named),
        _list("dxfs", dxfs), tables, "</styleSheet>",
    ))  # fmt: skip
    _styled(path, sheet, len(cells), rules)


def palette(path: Path) -> None:
    colors = "".join(f'<rgbColor rgb="00{k * 3:02X}{255 - k:02X}{k:02X}"/>' for k in range(64))
    sheet = (
        f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<styleSheet xmlns="{_MAIN}">'
        '<fonts count="2"><font><sz val="11"/><name val="Calibri"/></font><font><sz val="11"/>'
        '<color indexed="20"/><name val="Calibri"/></font></fonts><fills count="3"><fill>'
        "<patternFill "
        'patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill>'
        '<patternFill patternType="solid"><fgColor indexed="30"/><bgColor indexed="64"/>'
        "</patternFill>"
        '</fill></fills><borders count="1"><border><left/><right/><top/><bottom/><diagonal/>'
        "</border>"
        '</borders><cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/>'
        '</cellStyleXfs><cellXfs count="2"><xf numFmtId="0" fontId="0" fillId="0" borderId="0" '
        "xfId="
        '"0"/><xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" '
        'applyFill="1"/></cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" '
        f'builtinId="0"/></cellStyles><colors><indexedColors>{colors}</indexedColors><mruColors>'
        '<color rgb="FF112233"/><color rgb="FF445566"/></mruColors></colors></styleSheet>'
    )
    _styled(path, sheet, 2)


SOURCES: dict[str, Callable[[Path], None]] = {
    "cells": cells, "functions": functions, "sheets": sheets, "references": references,
    "constants": constants, "names": names, "arrays": arrays,
    "tables": tables, "settings": settings, "styles": styles, "palette": palette,
    "words": words, "what_if": what_if, **twin_layouts.SOURCES,
    **twin_rules.SOURCES,
    **twin_objects.SOURCES,
}  # fmt: skip
LISTED = {
    "references": (references, FORMULAS), "names": (names, NAMED),
    "protection": (twin_layouts.protection, list(twin_layouts.protections())),
    "table_worked": (twin_objects.table_worked, list(twin_objects.WORKED)),
}  # fmt: skip
"""The sources whose formulas, or sheets, are left out one by one where Excel refuses them."""


def build(out: Path) -> None:
    """The sources, for a look at them: no Excel."""
    out.mkdir(parents=True, exist_ok=True)
    for name, make in SOURCES.items():
        make(out / f"{name}.xlsx")


def _save(src: Path, twins: list[Path]) -> str:
    """Excel opens ``src`` and saves both; "saved", or the error it gave."""
    try:
        run = subprocess.run(
            ["osascript", str(HERE / "save_twins.applescript"), str(src), *map(str, twins)],
            capture_output=True, text=True, check=False, timeout=int(TIME_LIMIT),
        )  # fmt: skip
    except subprocess.TimeoutExpired:
        subprocess.run(
            ["osascript", str(HERE / "restore_alerts.applescript")], check=False, timeout=20
        )
        return "time limit"
    return "saved" if run.returncode == 0 else run.stderr.strip().rpartition("(")[2].rstrip(")")


def _refused(make: Callable[[Path, Sequence[str]], None], formulas: list[str]) -> list[str]:
    """What of a source (``make``) Excel does not open, formulas or sheets, found by halves."""
    src = CONTAINER / "xlio_refused_source.xlsx"
    twins = [CONTAINER / f"xlio_refused_twin.{kind}" for kind in KINDS]
    try:
        make(src, formulas)
        if _save(src, twins) == "saved":
            return []
    finally:
        for path in (src, *twins):
            path.unlink(missing_ok=True)
    if len(formulas) == 1:
        return formulas
    half = len(formulas) // 2
    return _refused(make, formulas[:half]) + _refused(make, formulas[half:])


def mac() -> Path:
    """The capture: ``tests/files/binary.tar.xz`` and ``tests/captures/binary_twins.tsv``."""
    return _capture(SOURCES, LISTED, FILES, SUITE, "mac")


def pivots() -> Path:
    """The capture of pivot tables: ``tests/files/binary_pivots.tar.xz`` and its ``.tsv``."""
    return _capture(twin_pivots.SOURCES, twin_pivots.LISTED, PIVOT_FILES, PIVOT_SUITE, "pivots")


def _capture(
    sources: Mapping[str, Callable[[Path], None]],
    listed: Mapping[str, tuple[Callable[[Path, Sequence[str]], None], list[str]]],
    files: Path,
    suite: str,
    action: str,
) -> Path:
    refuse_open_workbooks()
    version, edition = excel_version(), edition_line()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    files.mkdir(parents=True, exist_ok=True)
    lines = []
    for name, make in sources.items():
        src = CONTAINER / f"xlio_{name}_source.xlsx"
        twins = [CONTAINER / f"xlio_{name}_twin.{kind}" for kind in KINDS]
        for path in (src, *twins):
            path.unlink(missing_ok=True)
        make(src)
        try:
            outcome = _save(src, twins)
            if name in listed and outcome != "saved":
                by_list, formulas = listed[name]
                refused = _refused(by_list, formulas)
                lines += [f"{name}\trefused\t\t{text!r}" for text in refused]
                by_list(src, [f for f in formulas if f not in refused])
                outcome = _save(src, twins)
            lines.append(f"{name}\toutcome\t\t{outcome}")
            if outcome == "time limit":  # a prompt is up: Excel answers nothing more
                break
            for path in twins if outcome == "saved" else []:
                try:
                    kept = archives.plain(strip(path.read_bytes()))
                except SystemExit as left:  # a folder of this machine in it: not kept
                    lines.append(f"{name}\tleft out\t{name}{path.suffix}\t{left}")
                    continue
                (files / f"{name}{path.suffix}").write_bytes(kept)
                digest = hashlib.sha256(kept).hexdigest()
                lines.append(f"{name}\tfile\t{name}{path.suffix}\t{digest}")
        finally:
            for path in (src, *twins):
                path.unlink(missing_ok=True)
    head = [
        f"# suite: {suite} (capture/binary_twins.py {action}); Excel {version} for Mac",
        edition,
        "# locale (macOS's regional settings, as given in CAPTURE_LOCALE): " + regional_settings(),
        f"# captured: {datetime.date.today()}; method: each source built by "
        "capture/binary_twins.py, opened once and saved in both formats through AppleScript "
        "(save_twins.applescript); its parts then stored uncompressed (capture/archives.py), the "
        "SHA-256 of the file so stored",
        "case\tkind\tfile\tvalue",
    ]
    path = CAPTURES / f"{suite}.tsv"
    write_capture(path, head + lines)
    archives.pack(files)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "build": (build, ["out:path"], "write the sources, without Excel"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "pivots": (pivots, [], "run the capture of pivot tables in Excel for Mac"),
    })  # fmt: skip
