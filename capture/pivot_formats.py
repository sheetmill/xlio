"""What Excel writes refreshing pivot tables with formats of their own (``<formats>``).

    uv run python -m capture.pivot_formats write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.pivot_formats read JOB_DIR RESULT_DIR  # windows/pivot_formats.tsv
    uv run python -m capture.pivot_formats mac                      # pivot_formats.tsv

The templates of ``tests/files/pivot_formats`` (:data:`TEMPLATES`: format records and their
differential formats written into ``base.xlsx``, a pivot table Excel built: Region and Product on
the rows, Year on the columns, Sum of Amount) are written here, read by
``tests/test_pivot_formats.py``. The capture itself refreshes the templates of :data:`CASES`,
differential fills of the shapes Excel's own files hold besides a solid ``bgColor``: no fill
(``patternType="none"``), alone and after a red one, and a solid fill giving both colors. Each
case's template is opened, ``Next`` copied over ``Data`` and the table refreshed: on Windows by
the job's ``copy_range`` and ``refresh_pivot``, operations listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript (copy range, refresh table), and an ``.xlsx`` copy saved.
Recorded per case: sheet ``Pivot``'s cells with their formats resolved (:func:`records`).
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_totals

SUITE = "pivot_formats"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / "pivot_formats"
REF = "A1:D19"

# The templates' parts ------------------------------------------------------------------------

_FILL = '<dxf><fill><patternFill patternType="solid"><bgColor rgb="{}"/></patternFill></fill></dxf>'
_COLORS = {"red": "FFFF0000", "green": "FF00FF00", "blue": "FF0000FF", "yellow": "FFFFFF00"}
_LAB = 'dataOnly="0" labelOnly="1" fieldPosition="0"'
_LAB0 = 'dataOnly="0" labelOnly="1" outline="0" fieldPosition="0"'
_DAT = 'collapsedLevelsAreSubtotals="1" fieldPosition="0"'
_ALL = ('defaultSubtotal="1" sumSubtotal="1" countASubtotal="1" avgSubtotal="1" maxSubtotal="1" '
        'minSubtotal="1" productSubtotal="1" countSubtotal="1" stdDevSubtotal="1" '
        'stdDevPSubtotal="1" varSubtotal="1" varPSubtotal="1"')  # fmt: skip

Ref = tuple[int, list[int] | None, str]
Area = tuple[str, list[Ref]]

# case: (layout, [(dxf, area), ...], extra settings); an area: its attributes and references,
# each (field, x indexes or None, more attributes)
TEMPLATES: dict[str, tuple[str, list[tuple[str, Area]], dict[str, Any]]] = {
    "t_sub_lab": ("compact", [("red", (_LAB, [(0, [2], 'defaultSubtotal="1"')]))], {}),
    "t_allsub_data": ("compact", [("red", ('outline="0" fieldPosition="0"',
                                           [(0, [2], _ALL + ' selected="0"')]))], {}),
    "t_both_field": ("compact", [("red", ('dataOnly="0" outline="0" fieldPosition="0"',
                                          [(1, None, _ALL)]))], {}),
    "t_all_type": ("compact", [("red", ('type="all" dataOnly="0" outline="0" fieldPosition="0"',
                                        []))], {}),
    "t_all_data": ("compact", [("red", ('type="all" outline="0" fieldPosition="0"', []))], {}),
    "t_grandrow_both": ("compact", [("red", ('dataOnly="0" grandRow="1" outline="0" '
                                             'fieldPosition="0"', []))], {}),
    "t_order_a": ("compact", [("green", (_LAB, [(0, [0], "")])),
                              ("red", (_LAB, [(0, None, "")]))], {}),
    "t_order_b": ("compact", [("red", (_LAB, [(0, None, "")])),
                              ("green", (_LAB, [(0, [0], "")]))], {}),
    "t_merge": ("compact", [("yellow", ('outline="0" ' + _DAT, [])),
                            ("bold", (_DAT, [(0, [2], "")]))], {}),
    "t_numfmt": ("compact", [("red", ('outline="0" ' + _DAT, []))], {"data_numfmt": 3}),
    "t_numfmt2": ("compact", [("fmt:0.0", ('outline="0" ' + _DAT, []))], {"data_numfmt": 3}),
    "t_own": ("compact", [("red", (_LAB, [(0, [0], "")]))],
              {"own": {"A6": "italic", "B6": "fill"}}),
    "t_outline0": ("compact", [("red", (_LAB0, [(0, [0], "")]))], {}),
    "t_offset": ("compact", [("red", ('offset="B1" ' + _DAT, [(0, [2], "")]))], {}),
    "t_grandcol_lab": ("compact", [("red", ('dataOnly="0" labelOnly="1" grandCol="1" outline="0" '
                                            'fieldPosition="0"', []))], {}),
    "t_topright": ("compact", [("red", ('type="topRight" dataOnly="0" labelOnly="1" outline="0" '
                                        'fieldPosition="0"', []))], {}),
    "t_colbtn": ("compact", [("red", ('field="2" type="button" dataOnly="0" labelOnly="1" '
                                      'outline="0" axis="axisCol" fieldPosition="0"', []))], {}),
    "t_sel_swap": ("compact", [("red", (_LAB, [(0, [2], ""), (1, [1], 'selected="0"')]))], {}),
    "t_col_data": ("compact", [("red", (_DAT, [(2, [0], "")]))], {}),
    "t_prod_data": ("compact", [("red", (_DAT, [(1, [1], "")]))], {}),
    "h_bot_sub_lab": ("bottom", [("red", (_LAB, [(0, [2], 'defaultSubtotal="1"')]))], {}),
    "h_bot_allsub": ("bottom", [("red", ('outline="0" fieldPosition="0"',
                                         [(0, [2], _ALL + ' selected="0"')]))], {}),
    "h_bot_allsub_both": ("bottom", [("red", ('dataOnly="0" outline="0" fieldPosition="0"',
                                              [(0, None, _ALL)]))], {}),
    "h_bot_item_data": ("bottom", [("red", (_DAT, [(0, [2], "")]))], {}),
    "h_bot_outline0_data": ("bottom", [("red", ('outline="0" ' + _DAT, [(0, [2], "")]))], {}),
    "h_bot_outline0_lab": ("bottom", [("red", (_LAB0, [(0, [0], "")]))], {}),
    "h_cmp_outline0_data": ("compact", [("red", ('outline="0" ' + _DAT, [(0, [2], "")]))], {}),
    "h_tab_lab": ("tabular", [("red", (_LAB, [(0, [2], "")]))], {}),
    "h_tab_child": ("tabular", [("red", (_LAB, [(0, [2], 'selected="0"'), (1, [1], "")]))], {}),
    "h_tab_sel_swap": ("tabular", [("red", (_LAB, [(0, [2], ""), (1, [1], 'selected="0"')]))], {}),
    "h_tab_outline0": ("tabular", [("red", (_LAB0, [(0, [2], "")]))], {}),
    "h_tab_sub_lab": ("tabular", [("red", (_LAB, [(0, [2], 'defaultSubtotal="1"')]))], {}),
    "h_tab_allsub": ("tabular", [("red", ('outline="0" fieldPosition="0"',
                                          [(0, [2], _ALL + ' selected="0"')]))], {}),
    "h_tab_whole": ("tabular", [("red", ('type="all" dataOnly="0" outline="0" fieldPosition="0"',
                                         []))], {}),
    "h_tab_origin": ("tabular", [("red", ('type="origin" dataOnly="0" labelOnly="1" outline="0" '
                                          'fieldPosition="0"', []))], {}),
    "r_bot_lab": ("bottom", [("red", (_LAB, [(0, [2], "")]))], {}),
    "r_bot_child_data": ("bottom", [("red", (_DAT, [(0, [2], 'selected="0"'), (1, [1], "")]))], {}),
    "r_bot_col_data": ("bottom", [("red", (_DAT, [(2, [1], "")]))], {}),
    "r_tab_lab_o0": ("tabular", [("red", (_LAB0, [(0, [0], "")]))], {}),
    "r_tab_prod_all": ("tabular", [("red", (_LAB, [(1, None, "")]))], {}),
    "r_tab_item_data": ("tabular", [("red", (_DAT, [(0, [2], "")]))], {}),
    "r_tab_off_iv1": ("tabular", [("red", ('offset="IV1" ' + _LAB, [(0, [2], "")]))], {}),
    "r_tab_off_a2": ("tabular", [("red", ('offset="A2" ' + _LAB, [(0, [2], "")]))], {}),
    "r_tab_grand_lab": ("tabular", [("red", ('dataOnly="0" labelOnly="1" grandRow="1" '
                                             'outline="0" fieldPosition="0"', []))], {}),
    "r_cmp_o0_off_a2": ("compact", [("red", ('offset="A2" ' + _LAB0, [(0, [0], "")]))], {}),
}  # fmt: skip

# Workbooks Excel formatted, by layout (each input is <case>.xlsx)
FORMATTED = {
    "compact": ["col_item", "data_hdr", "grand_col", "grand_row", "keys_bold", "keys_val",
                "lab_child", "lab_east", "lab_item", "numfmt", "overlap", "row_full", "row_hdr",
                "sub_vals", "val_cell", "values", "west_block", "whole"],
    "bottom": ["o_bot_item", "o_bot_total"],
    "tabular": ["o_tab_region", "o_tab_total"],
    "two_values": ["b2_cell", "b2_col", "b2_hdr", "b2_row", "two_values"],
    "three_rows": ["c3_prod_val", "c3_year", "c3_year_line", "three_rows"],
}  # fmt: skip


def _sides(style: str, sides: str) -> str:
    return "".join(f'<{s} style="{style}"><color indexed="64"/></{s}>' for s in sides.split())


DXFS = {  # differential formats by name, of the shapes Excel's own files hold
    "box_medium": f"<dxf><border>{_sides('medium', 'left right top bottom')}</border></dxf>",
    "box_thin": f"<dxf><border>{_sides('thin', 'left right top bottom')}</border></dxf>",
    "bottom_thin": f"<dxf><border>{_sides('thin', 'bottom')}</border></dxf>",
    "sides_bare": "<dxf><border><left/><right/><top/><bottom/></border></dxf>",
    "box_inner": ("<dxf><border>" + _sides("thin", "left right top bottom")
                  + '<vertical style="thin"><color indexed="64"/></vertical>'
                  '<horizontal style="thin"><color indexed="64"/></horizontal></border></dxf>'),
    "inner_only": ('<dxf><border><horizontal style="thin"><color indexed="64"/></horizontal>'
                   "</border></dxf>"),
    "center": '<dxf><alignment horizontal="center" readingOrder="0"/></dxf>',
    "mixed": ('<dxf><font><b/></font><numFmt numFmtId="3" formatCode="#,##0"/>'
              '<alignment horizontal="center" readingOrder="0"/>'
              f"<border>{_sides('thin', 'left right bottom')}</border></dxf>"),
}  # fmt: skip


def dxf(spec: str) -> str:
    if spec in DXFS:
        return DXFS[spec]
    if spec in _COLORS:
        return _FILL.format(_COLORS[spec])
    if spec == "bold":
        return "<dxf><font><b/></font></dxf>"
    if spec == "none":
        return '<dxf><fill><patternFill patternType="none"/></fill></dxf>'
    if spec == "fgbg":  # solid, green given as the foreground, red as the background
        return (
            '<dxf><fill><patternFill patternType="solid"><fgColor rgb="FF00FF00"/>'
            '<bgColor rgb="FFFF0000"/></patternFill></fill></dxf>'
        )
    return f'<dxf><numFmt numFmtId="170" formatCode="{spec[4:]}"/></dxf>'


def area(spec: Area) -> str:
    attrs, refs = spec
    if not refs:
        return f"<pivotArea {attrs}/>"
    body = "".join(
        f'<reference field="{f}"{" " + more if more else ""}>'
        + "".join(f'<x v="{v}"/>' for v in xs or [])
        + "</reference>"
        for f, xs, more in refs
    )
    return f'<pivotArea {attrs}><references count="{len(refs)}">{body}</references></pivotArea>'


def template(
    layout: str,
    formats: list[tuple[str, Area]],
    extra: dict[str, Any],
    miss0: bool = False,
    base: Path = FILES / "base.xlsx",
) -> bytes:
    """``base`` with ``formats`` written into its pivot table, laid out as ``layout``."""
    out = io.BytesIO()
    with zipfile.ZipFile(base) as src, zipfile.ZipFile(out, "w") as dst:
        styles = src.read("xl/styles.xml").decode()
        for info in src.infolist():
            data = src.read(info)
            text = data.decode() if info.filename.endswith(".xml") else ""
            if info.filename == "xl/styles.xml":
                dxfs = "".join(dxf(d) for d, _ in formats)
                text = text.replace(
                    '<dxfs count="0"/>', f'<dxfs count="{len(formats)}">{dxfs}</dxfs>'
                )
                if extra.get("own"):  # an italic font and a fill of the cells' own
                    text = re.sub(r'<fonts count="1"([^>]*)>(.*?)</fonts>', lambda m: (
                        f'<fonts count="2"{m[1]}>{m[2]}<font><i/><sz val="11"/><color theme="1"/>'
                        '<name val="Calibri"/><family val="2"/><scheme val="minor"/></font>'
                        "</fonts>"),
                        text, flags=re.S)  # fmt: skip
                    text = re.sub(r'<fills count="2">(.*?)</fills>', lambda m: (
                        f'<fills count="3">{m[1]}<fill><patternFill patternType="solid"><fgColor '
                        'rgb="FF00B0F0"/><bgColor indexed="64"/></patternFill></fill></fills>'),
                        text, flags=re.S)  # fmt: skip
                    n = int(re.search(r'<cellXfs count="(\d+)">', text)[1])  # type: ignore[index]
                    text = text.replace(f'<cellXfs count="{n}">', f'<cellXfs count="{n + 2}">')
                    text = text.replace("</cellXfs>", (
                        '<xf numFmtId="0" fontId="1" fillId="0" borderId="0" xfId="0" '
                        'applyFont="1"/>'
                        '<xf numFmtId="0" fontId="0" fillId="2" borderId="0" xfId="0" '
                        'applyFill="1"/>'
                        "</cellXfs>"))  # fmt: skip
            elif info.filename == "xl/pivotTables/pivotTable1.xml":
                if formats:
                    body = "".join(f'<format dxfId="{i}">{area(a)}</format>'
                                   for i, (_, a) in enumerate(formats))  # fmt: skip
                    text = text.replace(
                        "</dataFields>",
                        f'</dataFields><formats count="{len(formats)}">{body}</formats>',
                    )
                row = '<pivotField axis="axisRow" showAll="0">'
                if layout == "bottom":  # Region's subtotals at the bottom of its groups
                    text = text.replace(
                        row, '<pivotField axis="axisRow" showAll="0" subtotalTop="0">', 1
                    )
                elif layout == "tabular":  # each field neither compact nor in outline form
                    text = text.replace(
                        row, '<pivotField axis="axisRow" compact="0" outline="0" showAll="0">'
                    )
                    text = text.replace('<pivotField axis="axisCol" showAll="0">',
                                        '<pivotField axis="axisCol" compact="0" outline="0" '
                                        'showAll="0">')  # fmt: skip
                elif layout == "outline":  # each row field in outline form
                    text = text.replace(row, '<pivotField axis="axisRow" compact="0" showAll="0">')
                if "data_numfmt" in extra:
                    text = re.sub(r'(<dataField [^>]*baseItem="0")',
                                  rf'\1 numFmtId="{extra["data_numfmt"]}"', text)  # fmt: skip
            elif info.filename == "xl/worksheets/sheet3.xml" and extra.get("own"):
                n = int(re.search(r'<cellXfs count="(\d+)"', styles)[1])  # type: ignore[index]
                for cell, which in extra["own"].items():
                    s = n + {"italic": 0, "fill": 1}[which]
                    text = re.sub(rf'<c r="{cell}"( s="\d+")?', f'<c r="{cell}" s="{s}"', text)
            elif info.filename == "xl/pivotCache/pivotCacheDefinition1.xml" and miss0:
                text = text.replace("<pivotCacheDefinition ",
                                    '<pivotCacheDefinition missingItemsLimit="0" ', 1)  # fmt: skip
            dst.writestr(info, text.encode() if text else data)
    return out.getvalue()


# Recording -----------------------------------------------------------------------------------


def _list(styles: str, name: str, tag: str) -> list[str]:
    m = re.search(rf"<{name}\b[^>]*?(?:/>|>(.*?)</{name}>)", styles, re.S)
    body = (m[1] or "") if m else ""
    return re.findall(rf"<{tag}\b[^>]*?/>|<{tag}\b[^>]*?>.*?</{tag}>", body, re.S)


def cells(data: bytes, borders: bool = False) -> dict[str, tuple[str, ...]]:
    """Sheet Pivot's cells: each value and its format (number format, font, fill, alignment,
    flags), as ``refreshed.tsv`` records them; ``borders``: each cell's border after them."""
    import xlio

    with zipfile.ZipFile(io.BytesIO(data)) as z:
        styles = z.read("xl/styles.xml").decode()
    xfs = _list(styles, "cellXfs", "xf")
    fonts, fills = _list(styles, "fonts", "font"), _list(styles, "fills", "fill")
    edges = _list(styles, "borders", "border")
    codes = dict(re.findall(r'<numFmt numFmtId="(\d+)" formatCode="([^"]*)"', styles))
    out = {}
    for c in xlio.open(io.BytesIO(data))["Pivot"].cells():
        xf = xfs[c.style]
        a = dict(re.findall(r'(\w+)="([^"]*)"', xf.split(">")[0]))
        align = re.search(r"<alignment[^>]*/>", xf)
        number = a.get("numFmtId", "0")
        flags = " ".join(sorted(k for k in a if k.startswith("apply") or k == "pivotButton"))
        out[f"{c.column},{c.row}"] = (repr(c.value), codes.get(number, number),
                                      fonts[int(a.get("fontId", 0))],
                                      fills[int(a.get("fillId", 0))],
                                      align[0] if align else "", flags)  # fmt: skip
        if borders:
            out[f"{c.column},{c.row}"] += (edges[int(a.get("borderId", 0))],)
    return out


_VALUES = 'outline="0" collapsedLevelsAreSubtotals="1" fieldPosition="0"'
# case: the template's format records (the compact layout)
CASES: dict[str, list[tuple[str, Area]]] = {
    "fill_none": [("none", (_VALUES, []))],
    "fill_none_after": [("red", (_VALUES, [])), ("none", (_VALUES, []))],
    "fill_none_labels": [("red", (_LAB, [(0, None, "")])), ("none", (_LAB, [(0, [2], "")]))],
    "fill_fgbg": [("fgbg", (_VALUES, []))],
}


def _base(case: str) -> bytes:
    return template("compact", CASES[case], {})


def records(data: bytes) -> list[list[str]]:
    """Sheet ``Pivot``'s cells: each value and its format resolved."""
    return [["cell", cell, *value] for cell, value in cells(data).items()]


def bordered(data: bytes) -> list[list[str]]:
    """As :func:`records`, each cell's border too."""
    return [["cell", cell, *value] for cell, value in cells(data, borders=True).items()]


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {
        case: [
            {"op": "copy_range", "range": f"Next!{REF}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
        for case in CASES
    }


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose pivot table has formats of its own, copy a changed "
        "source over the pivot's source, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_formats.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's template (written by",
        "  capture/pivot_formats.py), copies a changed source over the pivot's source,",
        "  refreshes the pivot table (copy_range, refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_formats.py", method, job, result, _steps(),
                          records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_formats.tsv``."""
    method = (
        "each case's template (written by capture/pivot_formats.py into a pivot table Excel "
        "built) opened, the changed source copied over the pivot's source and the pivot table "
        "refreshed through AppleScript (copy range, refresh table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_formats.py", list(CASES), _base,
                                      lambda _: REF, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
