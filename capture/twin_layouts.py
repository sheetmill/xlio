"""The sources of ``capture/binary_twins.py`` for a sheet's layout, written as XML by hand.

Each sheet of a source has one setting, or a few that go together, so that a difference between
the two files Excel saves names what it is about.

- ``sizes``: column widths and row heights, set and not, hidden, with a format, best fit, outlines
  open and collapsed, thick edges, the sheet's own default sizes.
- ``views``: frozen and split panes, the three views and their zooms, everything a view shows or
  hides, selections of several ranges, tab colors.
- ``windows``: two windows, each with its own view of the sheets; ``small_window``: hidden and
  minimized ones.
- ``printing``: paper, orientation, scaling, order, comments, errors, margins, headers and footers
  of each kind of page, manual breaks.
- ``protection``: the sheets' protection, with either kind of password and none, each permission by
  itself, protected ranges. ``locked``, ``locked_strong``: the workbook's.
- ``charts``: chart sheets with a tab color, a zoom, a page setup and protection.
"""

from __future__ import annotations

import re
import zipfile
from collections.abc import Iterable, Sequence
from pathlib import Path
from typing import Any

from xlio._protection import password_hash

MAIN = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
RELATED = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
Sheet = tuple[str, str, str, str]  # its name; the XML before the cells; the rows; what follows
ROW = '<row r="1"><c r="A1"><v>1</v></c></row>'
SALT = 'algorithmName="SHA-512" hashValue="{hash}" saltValue="{salt}" spinCount="1000"'


def rewrite(path: Path, change: dict[str, Any]) -> None:
    """Replace parts of the workbook at ``path``: a name's new bytes, or a function of the old."""
    with zipfile.ZipFile(path) as z:
        parts = {n: z.read(n) for n in z.namelist()}
    for name, new in change.items():
        parts[name] = new(parts[name].decode()).encode() if callable(new) else new.encode()
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for name, data in parts.items():
            z.writestr(name, data)


def written(path: Path, sheets: Iterable[Sheet], views: str = "", protection: str = "") -> None:
    """A workbook of ``sheets``, with two formats besides the usual one."""
    import datetime

    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    wb.set_properties({"created": datetime.datetime(2026, 1, 1)})
    looks = [wb.add_format({"bold": True}), wb.add_format({"bg_color": "#FFFF00"})]
    change: dict[str, Any] = {}
    for k, (name, head, rows, tail) in enumerate(sheets, 1):
        ws = wb.add_worksheet(name)
        for c, look in enumerate(looks):
            ws.write_blank(0, c, None, look)
        change[f"xl/worksheets/sheet{k}.xml"] = (
            f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<worksheet xmlns="{MAIN}" '
            f'xmlns:r="{RELATED}">{head}<sheetData>{rows}</sheetData>{tail}</worksheet>'
        )
    wb.close()

    def book(text: str) -> str:
        if views:
            text = re.sub("<bookViews>.*</bookViews>", f"<bookViews>{views}</bookViews>", text)
        return text.replace("<bookViews>", protection + "<bookViews>")

    rewrite(path, {**change, "xl/workbook.xml": book})


def _rows(looks: dict[int, str], last: int = 12) -> str:
    return "".join(
        f'<row r="{r}"{" " + looks[r] if r in looks else ""}><c r="A{r}"><v>{r}</v></c></row>'
        for r in range(1, last + 1)
    )


def sizes(path: Path) -> None:
    columns = "".join(f"<col {c}/>" for c in (
        'min="1" max="1" width="20.5" customWidth="1"',
        'min="2" max="3" width="3.25" customWidth="1" style="1"',
        'min="4" max="4" width="12" bestFit="1" customWidth="1"',
        'min="5" max="5" width="9" hidden="1" customWidth="1"',
        'min="6" max="6" width="0" hidden="1" customWidth="1"',
        'min="7" max="7" width="255" customWidth="1"',
        'min="8" max="9" width="9.140625" style="2"', 'min="10" max="10" width="11" phonetic="1"',
        'min="16000" max="16384" width="5" customWidth="1"',
    ))  # fmt: skip
    rows = {
        1: 'ht="30" customHeight="1"', 2: 'ht="12.75" customHeight="1"', 3: 'hidden="1"',
        4: 'ht="0" customHeight="1"', 5: 's="1" customFormat="1"', 6: 'ht="409.5" customHeight="1"',
        7: 'ht="33.3" customHeight="1"', 8: 'thickTop="1"', 9: 'thickBot="1"', 10: 'ph="1"',
        11: 's="2" customFormat="1" ht="15" customHeight="1"', 12: 'ht="22"',
    }  # fmt: skip
    outline = "".join(f"<col {c}/>" for c in (
        'min="2" max="3" width="9" outlineLevel="2"', 'min="4" max="4" width="9" outlineLevel="1"',
        'min="6" max="7" width="9" outlineLevel="1" hidden="1"',
        'min="8" max="8" width="9" collapsed="1"',
    ))  # fmt: skip
    levels = {
        2: 'outlineLevel="1"', 3: 'outlineLevel="2"', 4: 'outlineLevel="7"',
        6: 'outlineLevel="1" hidden="1"', 7: 'outlineLevel="1" hidden="1"', 8: 'collapsed="1"',
    }  # fmt: skip
    empty = '<row r="3" ht="40" customHeight="1"/><row r="5" hidden="1"/><row r="9" s="1" '
    empty += 'customFormat="1"/><row r="1048576" ht="50" customHeight="1"/>'

    def shaped(attributes: str) -> str:
        return f"<sheetFormatPr {attributes}/>"

    usual = shaped('defaultRowHeight="15"')
    written(path, [
        ("Sized", usual + f"<cols>{columns}</cols>", _rows(rows), ""),
        ("Outline", shaped('defaultRowHeight="15" outlineLevelRow="7" outlineLevelCol="2"')
         + f"<cols>{outline}</cols>", _rows(levels), ""),
        ("Summary first", '<sheetPr><outlinePr applyStyles="1" summaryBelow="0" summaryRight="0" '
         'showOutlineSymbols="0"/></sheetPr>' + shaped('defaultRowHeight="15" outlineLevelRow="1"'),
         _rows({2: 'collapsed="1"', 3: 'outlineLevel="1" hidden="1"'}), ""),
        ("Empty rows", usual, empty, ""),
        ("Default sizes", shaped('defaultColWidth="14.5" defaultRowHeight="24" customHeight="1"'),
         _rows({2: 'ht="15" customHeight="1"'}, 4), ""),
        ("Base width", shaped('baseColWidth="12" defaultRowHeight="15"'), ROW, ""),
        ("Rows hidden", shaped('defaultRowHeight="15" zeroHeight="1"'), ROW, ""),
        ("Thick rows", shaped('defaultRowHeight="15.75" thickTop="1" thickBottom="1"'), ROW, ""),
    ])  # fmt: skip


def views(path: Path) -> None:
    def seen(attributes: str = "", inside: str = "") -> str:
        view = f'<sheetView {attributes} workbookViewId="0">{inside}</sheetView>'
        return f"<sheetViews>{view}</sheetViews>"

    def chosen(cell: str, where: str = "", pane: str = "") -> str:
        inside = f'pane="{pane}" ' if pane else ""
        return f'<selection {inside}activeCell="{cell}" sqref="{where or cell}"/>'

    corners = "".join(chosen(c, pane=p) for c, p in (
        ("D1", "topRight"), ("A5", "bottomLeft"), ("E7", "bottomRight")))  # fmt: skip
    cases = {
        "Frozen rows": seen(inside='<pane ySplit="2" topLeftCell="A3" activePane="bottomLeft" '
                            'state="frozen"/>' + chosen("B4", pane="bottomLeft")),
        "Frozen columns": seen(inside='<pane xSplit="1" topLeftCell="B1" activePane="topRight" '
                               'state="frozen"/>' + chosen("C1", pane="topRight")),
        "Frozen both": seen(inside='<pane xSplit="3" ySplit="4" topLeftCell="E7" '
                            'activePane="bottomRight" state="frozen"/>' + corners),
        "Frozen untouched": seen(inside='<pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" '
                                 'state="frozen"/><selection pane="bottomLeft"/>'),
        "Frozen split": seen(inside='<pane xSplit="1" ySplit="1" topLeftCell="B2" '
                             'activePane="bottomRight" state="frozenSplit"/>'
                             + chosen("B2", pane="bottomRight")),
        "Split": seen(inside='<pane xSplit="2400" ySplit="1500" topLeftCell="C6" '
                      'activePane="topRight"/>' + chosen("B2") + corners),
        "Split rows": seen(inside='<pane ySplit="1800" topLeftCell="A9"/>' + chosen("A2")),
        "Preview": seen('view="pageBreakPreview" zoomScale="60" zoomScaleNormal="85" '
                        'zoomScaleSheetLayoutView="60"'),
        "Preview larger": seen('view="pageBreakPreview" zoomScale="75" zoomScaleNormal="100" '
                               'zoomScaleSheetLayoutView="75"'),
        "Preview before": seen('zoomScaleNormal="100" zoomScaleSheetLayoutView="60"'),
        "Preview before 75": seen('zoomScaleNormal="100" zoomScaleSheetLayoutView="75"'),
        "Preview usual": seen('view="pageBreakPreview" zoomScaleNormal="100" '
                              'zoomScaleSheetLayoutView="100"'),
        "Layout before": seen('zoomScaleNormal="100" zoomScalePageLayoutView="100"'),
        "Layout before 60": seen('zoomScaleNormal="100" zoomScalePageLayoutView="60"'),
        "Page layout": seen('view="pageLayout" zoomScale="75" zoomScaleNormal="100" '
                            'zoomScalePageLayoutView="75"'),
        "No ruler": seen('showRuler="0" showWhiteSpace="0" view="pageLayout"'),
        "Zoomed": seen('zoomScale="150" zoomScaleNormal="150"'),
        "Smallest": seen('zoomScale="10" zoomScaleNormal="10"'),
        "Bare": seen('showGridLines="0" showRowColHeaders="0" showZeros="0"'),
        "Formulas": seen('showFormulas="1" showOutlineSymbols="0"'),
        "Right to left": seen('rightToLeft="1"'),
        "Grid color": seen('defaultGridColor="0" colorId="10"'),
        "Scrolled": seen('topLeftCell="D20"', chosen("F25")),
        "Several": seen(inside='<selection activeCell="C5" activeCellId="1" sqref="A1:B2 C4:D6 F9"'
                        "/>"),
        "Whole": seen(inside='<selection activeCell="A3" sqref="A3:XFD3"/>'),
        "Protected windows": seen('windowProtection="1"'),
        "Two selected": seen('tabSelected="1"'),
    }  # fmt: skip
    tabs = ['<sheetPr><tabColor rgb="FFFF0000"/></sheetPr>',
            '<sheetPr><tabColor theme="4" tint="0.39997558519241921"/></sheetPr>',
            '<sheetPr><tabColor indexed="12"/></sheetPr>',
            '<sheetPr codeName="Mine" published="0" syncVertical="1" syncRef="B2" '
            'transitionEvaluation="1" transitionEntry="1" '
            'enableFormatConditionsCalculation="0"/>']  # fmt: skip
    written(path, [
        *((name, head, ROW, "") for name, head in cases.items()),
        *((f"Tab {k}", head, ROW, "") for k, head in enumerate(tabs)),
        ("Not seen", "", ROW, ""),
    ])  # fmt: skip


def windows(path: Path) -> None:
    shown = '<sheetView {} workbookViewId="0"/><sheetView {} workbookViewId="1">{}</sheetView>'
    first = shown.format('tabSelected="1"', 'showGridLines="0" zoomScale="80"',
                         '<selection activeCell="C3" sqref="C3"/>')  # fmt: skip
    second = shown.format("", 'tabSelected="1" rightToLeft="1"', "")
    written(
        path,
        [(f"S{k}", f"<sheetViews>{v}</sheetViews>", ROW, "") for k, v in
         enumerate((first, second, first.replace(' tabSelected="1"', "")), 1)],
        '<workbookView xWindow="1000" yWindow="1200" windowWidth="20000" windowHeight="12000" '
        'tabRatio="750"/><workbookView showHorizontalScroll="0" showVerticalScroll="0" '
        'showSheetTabs="0" xWindow="-500" yWindow="600" windowWidth="16000" windowHeight="9000" '
        'firstSheet="1" activeTab="1" autoFilterDateGrouping="0"/>',
    )  # fmt: skip


def small_window(path: Path) -> None:
    """A second window that is hidden and a third that is minimized."""
    size = 'xWindow="0" yWindow="0" windowWidth="9000" windowHeight="8000"'
    written(path, [("Data", "", ROW, "")], f'<workbookView {size}/><workbookView '
            f'visibility="hidden" {size}/><workbookView minimized="1" {size}/>')  # fmt: skip


def printing(path: Path) -> None:
    margins = '<pageMargins left="0.7" right="0.7" top="0.75" bottom="0.75" header="0.3" '
    margins += 'footer="0.3"/>'

    def page(attributes: str) -> str:
        return f"{margins}<pageSetup {attributes}/>"

    def header(attributes: str, **texts: str) -> str:
        inside = "".join(f"<{name}>{text}</{name}>" for name, text in texts.items())
        return f"{margins}<headerFooter {attributes}>{inside}</headerFooter>"

    fits = '<sheetPr><pageSetUpPr fitToPage="1"/></sheetPr>'
    cases: dict[str, tuple[str, str]] = {
        "A4 landscape": ("", page('paperSize="9" orientation="landscape"')),
        "Portrait": ("", page('orientation="portrait" scale="55"')),
        "Letter": ("", page('paperSize="1" copies="3"')),
        "Fit wide": (fits, page('paperSize="9" fitToHeight="0" orientation="portrait"')),
        "Fit both": (fits, page('fitToWidth="2" fitToHeight="5"')),
        "No auto breaks": ('<sheetPr><pageSetUpPr autoPageBreaks="0"/></sheetPr>', margins),
        "First page": ("", page('firstPageNumber="7" useFirstPageNumber="1"')),
        "First page negative": ("", page('firstPageNumber="-3" useFirstPageNumber="1"')),
        "First page unused": ("", page('firstPageNumber="5"')),
        "Over": ("", page('pageOrder="overThenDown" blackAndWhite="1" draft="1"')),
        "Comments": ("", page('cellComments="asDisplayed" errors="blank"')),
        "Comments at end": ("", page('cellComments="atEnd" errors="dash"')),
        "Errors": ("", page('errors="NA" horizontalDpi="300" verticalDpi="1200"')),
        "Margins": ("", '<pageMargins left="0" right="1.25" top="0.1" bottom="2" '
                    'header="0.05" footer="0.33333333333333331"/>'),
        "Options": ("", '<printOptions horizontalCentered="1" verticalCentered="1" headings="1" '
                    'gridLines="1"/>' + margins),
        "Grid only": ("", f'<printOptions gridLines="1"/>{margins}'),
        "Header": ("", header("", oddHeader="&amp;L&amp;D&amp;C a &lt;b&gt; &amp;R&amp;P",
                              oddFooter=" &amp;C&amp;&quot;Arial,Bold&quot;&amp;14Page\n2 ")),
        "Header each": ("", header(
            'differentOddEven="1" differentFirst="1" scaleWithDoc="0" alignWithMargins="0"',
            oddHeader="&amp;Codd", oddFooter="&amp;Codd f", evenHeader="&amp;Ceven",
            evenFooter="&amp;Ceven f", firstHeader="&amp;Cfirst", firstFooter="&amp;Cfirst f")),
        "Header first": ("", header('differentFirst="1"', oddHeader="&amp;Rx",
                                    firstFooter="&amp;Ly")),
        "Header unused": ("", header("", oddHeader="&amp;Cz", evenHeader="&amp;Ceven",
                                     firstHeader="&amp;Cfirst")),
        "Breaks": ("", margins + '<rowBreaks count="3" manualBreakCount="3"><brk id="5" '
                   'max="16383" man="1"/><brk id="20" max="16383" man="1"/><brk id="40" min="1" '
                   'max="3" man="1"/></rowBreaks><colBreaks count="1" manualBreakCount="1">'
                   '<brk id="4" max="1048575" man="1"/></colBreaks>'),
    }  # fmt: skip
    written(path, [(name, head, _rows({}, 60), tail) for name, (head, tail) in cases.items()])


def protections() -> dict[str, str]:
    """Each sheet of ``protection``: its name and its elements."""
    held = strong()
    names = ("objects", "scenarios", "formatCells", "formatColumns", "formatRows",
             "insertColumns", "insertRows", "insertHyperlinks", "deleteColumns", "deleteRows",
             "selectLockedCells", "sort", "autoFilter", "pivotTables",
             "selectUnlockedCells")  # fmt: skip
    on = 'sheet="1" objects="1" scenarios="1"'
    return {
        "Usual": f"<sheetProtection {on}/>",
        "Bare": '<sheetProtection sheet="1"/>',
        "Not on": '<sheetProtection password="CC1A" formatCells="0"/>',
        "Legacy": f'<sheetProtection password="CC1A" {on}/>',
        "Short legacy": f'<sheetProtection password="00FF" {on}/>',
        "Strong": f"<sheetProtection {held} {on}/>",
        "Everything allowed": '<sheetProtection sheet="1" '
        + " ".join(f'{n}="0"' for n in names) + "/>",
        "Everything forbidden": '<sheetProtection sheet="1" '
        + " ".join(f'{n}="1"' for n in names) + "/>",
        **{f"Only {n}": f'<sheetProtection sheet="1" {n}='
           f'"{1 if n in ("objects", "scenarios") or n.startswith("select") else 0}"/>'
           for n in names},
        "Ranges": f"<sheetProtection {on}/><protectedRanges>"
        '<protectedRange sqref="A1:B2 D4" name="Open"/><protectedRange password="CC1A" sqref="C3" '
        f'name="Old and short"/><protectedRange {held} sqref="E5:E9" name="Strong"/>'
        "</protectedRanges>",
        "Ranges alone": '<protectedRanges><protectedRange sqref="A1" name="Alone"/>'
        "</protectedRanges>",
    }  # fmt: skip


def strong() -> str:
    """The attributes of a password's hash, always the same."""
    made = password_hash("secret", salt=bytes(range(16)), spin_count=1000)
    return SALT.format(hash=made.hash, salt=made.salt)


def protection(path: Path, only: Sequence[str] = ()) -> None:
    held = protections()
    written(path, [(name, "", ROW, held[name]) for name in only or held])


def locked_strong(path: Path) -> None:
    book = re.sub(r"(?<= )([a-z])", lambda m: "workbook" + m[1].upper(), " " + strong())
    written(path, [("Data", "", ROW, "")],
            protection=f'<workbookProtection{book} lockStructure="1"/>')  # fmt: skip


def locked(path: Path) -> None:
    written(path, [("Data", "", ROW, "")],
            protection='<workbookProtection workbookPassword="CC1A" lockStructure="1" '
            'lockWindows="1"/>')  # fmt: skip


def charts(path: Path) -> None:
    import datetime

    import xlsxwriter

    wb = xlsxwriter.Workbook(str(path))
    wb.set_properties({"created": datetime.datetime(2026, 1, 1)})
    ws = wb.add_worksheet("Data")
    ws.write_column(0, 0, [1, 2, 3])
    for k in range(4):
        cs = wb.add_chartsheet(f"Chart {k}")
        chart = wb.add_chart({"type": "column"})
        chart.add_series({"values": "=Data!$A$1:$A$3"})
        cs.set_chart(chart)
        if k == 1:
            cs.set_tab_color("#00B050")
            cs.set_zoom(75)
            cs.set_portrait()
            cs.set_paper(9)
            cs.set_header("&Chead")
            cs.set_margins(left=1, right=0.5)
        elif k == 2:
            cs.protect("", {"objects": False})
        elif k == 3:
            cs.protect("secret")
    wb.close()


SOURCES = {
    "sizes": sizes, "views": views, "windows": windows, "small_window": small_window,
    "printing": printing,
    "protection": protection, "locked": locked,
    "locked_strong": locked_strong, "charts": charts,
}  # fmt: skip
