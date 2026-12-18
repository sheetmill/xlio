"""What Excel writes of a pivot chart when its pivot table's whole range is cleared or deleted.

    uv run python -m capture.pivot_chart_unlink write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_chart_unlink read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_chart_unlink mac                      # <suite>.tsv

Each base is a table Excel built for another capture (``BASES``) with two pivot charts of it added
as parts, one on the table's sheet ``Pivot`` and one on sheet ``Next``, each a column chart related
from the sheet's drawing and linked to the table by ``c:pivotSource`` (named with the workbook's own
file name, as Excel names it); their series name the table's cells as Excel's pivot charts do and
hold no caches, which Excel fills from the table when it opens the file. ``basic``: rows ``Region``,
columns ``Fruit``, three series with a blank point; ``nest``: two row fields in compact form, one
series whose categories have two levels. ``cached``: ``basic`` with the charts' series holding
caches of the table's item rows alone, their references reaching the grand total row. From
``cached``, one difference each: ``one`` holds its first series alone, ``spelled`` writes its values
as Excel's integers and skips no point, and ``saved`` is ``cached`` as Excel for Windows saved it
(``tests/files``). ``nested`` is ``nest`` as Excel for Windows saved it, its categories' cache of
two levels; ``formats`` is ``saved`` with its table's values, the field and its cells, in the number
format ``#,##0.00``, its caches' format with them. Each case (``CASES``) makes one sheet the active
one when the workbook opens (``Data``, the bases' own, or ``Pivot`` or ``Next``), opens a base, and
saves it unchanged, clears all over the table's whole range (on Windows the job's ``clear``, on the
Mac ``clear range``), or deletes the rows the table stands on (``delete``; ``delete range ... shift
shift up``), and saves an ``.xlsx`` copy. Recorded per case as for ``pivot_remove``, with each chart
part whole. Nothing here drives Excel unless told to.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_remove, pivot_totals
from capture.pivot_load import _one_line, anonymous

SUITE = "pivot_chart_unlink"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files"
BASES = {
    "basic": "pivot_refresh/basic.before",
    "nest": "pivot_refresh/nest.before",
    "cached": "pivot_refresh/basic.before",
    "one": "pivot_refresh/basic.before",
    "spelled": "pivot_refresh/basic.before",
    "saved": "pivot_chart_unlink/cached",
    "nested": "pivot_chart_unlink/nest",
    "formats": "pivot_chart_unlink/cached",
}
_CACHED = ("cached", "one", "spelled")
# case: its base, what is done to the table's range (nothing, Clear All, its rows deleted) and
# the sheet active when the workbook opens
CASES: dict[str, tuple[str, str, str]] = {
    "basic_none": ("basic", "none", "Data"),
    "basic_clear": ("basic", "clear", "Data"),
    "basic_rows": ("basic", "rows", "Data"),
    "nest_none": ("nest", "none", "Data"),
    "nest_clear": ("nest", "clear", "Data"),
    "basic_clear_pivot": ("basic", "clear", "Pivot"),
    "basic_clear_next": ("basic", "clear", "Next"),
    # basic's charts holding caches of the table's item rows alone, their references reaching
    # the grand total row: what Excel writes of the references when the table goes
    "cached_none": ("cached", "none", "Data"),
    "cached_clear": ("cached", "clear", "Data"),
    "cached_rows": ("cached", "rows", "Data"),
    "cached_clear_pivot": ("cached", "clear", "Pivot"),
    "cached_clear_next": ("cached", "clear", "Next"),
    "cached_rows_pivot": ("cached", "rows", "Pivot"),
    "cached_rows_next": ("cached", "rows", "Next"),
    # what decides the form of a chart with caches, one difference from ``cached`` at a time
    **{f"{base}_clear{at}": (base, "clear", sheet) for base in ("saved", "one", "spelled")
       for at, sheet in (("", "Data"), ("_pivot", "Pivot"))},
    # the literals of two category levels, and of values in a number format
    **{f"{base}_{what}": (base, what, "Data") for base in ("nested", "formats")
       for what in ("none", "clear")},
}  # fmt: skip
_SHEETS = ("Data", "Next", "Pivot")  # the bases' sheets, in order
_NS = (
    'xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
    'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" '
    'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
)
_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
_HEAD = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
_RELS = (
    _HEAD + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
    "</Relationships>"
)


def _series(base: str) -> list[tuple[str, str, str, str]]:
    """Each series' name, categories, values and categories' element, as Excel's pivot charts
    name the table's cells (sheet ``Pivot``, table ``PT``)."""
    # A3:E8: column labels on row 4, items on rows 5 to 7, totals on 8
    if base in ("basic", *_CACHED):
        return [(f"Pivot!${c}$4", "Pivot!$A$5:$A$8", f"Pivot!${c}$5:${c}$8", "strRef")
                for c in ("B" if base == "one" else "BCD")]  # fmt: skip
    return [("Pivot!$B$3", "Pivot!$A$4:$A$12", "Pivot!$B$4:$B$12", "multiLvlStrRef")]


def _caches(base: str) -> list[tuple[str, str, str]]:
    """For ``cached``: each series' name, categories and values caches, of the table's item
    rows alone (rows 5 to 7, read from the base); empty strings for the other bases."""
    if base not in _CACHED:
        return [("", "", "")] * len(_series(base))
    import xlio

    with xlio.open(FILES / f"{BASES[base]}.xlsx") as book:
        sheet = book["Pivot"]
        cells = {(c.row, c.column): c.value for c in sheet.cells()}

    def pts(values: list[object]) -> str:
        return f'<c:ptCount val="{len(values)}"/>' + "".join(
            f'<c:pt idx="{i}"><c:v>{v}</c:v></c:pt>' for i, v in enumerate(values) if v is not None
        )

    def number(value: object) -> object:
        """A value; as ``spelled`` writes it, Excel's integer, a blank point as 0."""
        return int(value or 0) if base == "spelled" else value  # type: ignore[call-overload]

    items = [cells.get((r, 1)) for r in range(5, 8)]
    out = []
    for col in (2,) if base == "one" else (2, 3, 4):
        name = cells.get((4, col))
        out.append((f"<c:strCache>{pts([name])}</c:strCache>",
                    f"<c:strCache>{pts(items)}</c:strCache>",
                    f"<c:numCache><c:formatCode>General</c:formatCode>"
                    f"{pts([number(cells.get((r, col))) for r in range(5, 8)])}"
                    "</c:numCache>"))  # fmt: skip
    return out


def _chart(book: str, base: str) -> bytes:
    """A column chart of table ``PT`` on sheet ``Pivot``, as a pivot chart without caches
    (``cached``: with caches of the item rows)."""
    series = "".join(
        f'<c:ser><c:idx val="{k}"/><c:order val="{k}"/><c:tx><c:strRef><c:f>{tx}</c:f>{tc}'
        f"</c:strRef></c:tx><c:cat><c:{kind}><c:f>{cat}</c:f>{cc}</c:{kind}></c:cat><c:val>"
        f"<c:numRef><c:f>{val}</c:f>{vc}</c:numRef></c:val></c:ser>"
        for k, ((tx, cat, val, kind), (tc, cc, vc)) in enumerate(
            zip(_series(base), _caches(base), strict=True)
        )
    )
    return (
        f"{_HEAD}<c:chartSpace {_NS}>"
        '<c:date1904 val="0"/><c:roundedCorners val="0"/>'
        f'<c:pivotSource><c:name>[{book}]Pivot!PT</c:name><c:fmtId val="0"/></c:pivotSource>'
        '<c:chart><c:autoTitleDeleted val="0"/><c:pivotFmts><c:pivotFmt><c:idx val="0"/>'
        '</c:pivotFmt></c:pivotFmts><c:plotArea><c:layout/><c:barChart><c:barDir val="col"/>'
        f'<c:grouping val="clustered"/><c:varyColors val="0"/>{series}'
        '<c:gapWidth val="150"/><c:axId val="1"/><c:axId val="2"/></c:barChart>'
        '<c:catAx><c:axId val="1"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
        '<c:delete val="0"/><c:axPos val="b"/><c:crossAx val="2"/></c:catAx>'
        '<c:valAx><c:axId val="2"/><c:scaling><c:orientation val="minMax"/></c:scaling>'
        '<c:delete val="0"/><c:axPos val="l"/><c:crossAx val="1"/></c:valAx></c:plotArea>'
        '<c:legend><c:legendPos val="r"/></c:legend><c:plotVisOnly val="1"/></c:chart>'
        "</c:chartSpace>"
    ).encode()


def _drawing(n: int, col: int) -> bytes:
    """A drawing of one chart frame, ``Chart n``, at column ``col`` (from 0), row 13."""
    return (
        f"{_HEAD}<xdr:wsDr "
        'xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" '
        f'xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="{_REL}">'
        f"<xdr:twoCellAnchor><xdr:from><xdr:col>{col}</xdr:col><xdr:colOff>0</xdr:colOff>"
        "<xdr:row>13</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to>"
        f"<xdr:col>{col + 7}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>28</xdr:row>"
        '<xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr>'
        f'<xdr:cNvPr id="2" name="Chart {n}"/><xdr:cNvGraphicFramePr/>'
        '</xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm>'
        '<a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">'
        '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" '
        f'r:id="rId1"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/>'
        "</xdr:twoCellAnchor></xdr:wsDr>"
    ).encode()


def _sheet_part(parts: dict[str, bytes], name: str) -> str:
    book, rels = parts["xl/workbook.xml"].decode(), parts["xl/_rels/workbook.xml.rels"].decode()
    rid = re.search(rf'<sheet [^>]*name="{name}"[^>]*r:id="(\w+)"', book)
    assert rid is not None
    target = re.search(rf'<Relationship [^>]*Id="{rid[1]}"[^>]*>', rels)
    assert target is not None
    found = re.search(r'Target="/?(?:xl/)?([^"]+)"', target[0])
    assert found is not None
    return "xl/" + found[1]


def base(name: str, book: str, active: str = "Data") -> bytes:
    """Base ``name`` with its two pivot charts, linked through the workbook file name ``book``,
    and ``active`` the active sheet."""
    with zipfile.ZipFile(FILES / f"{BASES[name]}.xlsx") as z:
        parts = {i.filename: z.read(i) for i in z.infolist()}
    if active != "Data":
        tab = _SHEETS.index(active)
        parts["xl/workbook.xml"] = parts["xl/workbook.xml"].replace(
            b"<workbookView ", b'<workbookView activeTab="%d" ' % tab, 1)  # fmt: skip
        for sheet in _SHEETS:
            part = _sheet_part(parts, sheet)
            xml = parts[part].replace(b' tabSelected="1"', b"")
            if sheet == active:
                xml = xml.replace(b"<sheetView ", b'<sheetView tabSelected="1" ', 1)
            parts[part] = xml
    if BASES[name].startswith(f"{SUITE}/"):  # Excel's save, its charts in it: linked to this file
        for n in (1, 2):
            part = f"xl/charts/chart{n}.xml"
            parts[part] = re.sub(rb"(<c:pivotSource><c:name>)\[[^]]*\]",
                                 rb"\1[" + book.encode() + b"]", parts[part])  # fmt: skip
            if name == "formats":  # as Excel fills the caches from the table's cells
                parts[part] = parts[part].replace(
                    b"<c:formatCode>General<", b"<c:formatCode>#,##0.00<"
                )
        return _formatted(_zipped(parts)) if name == "formats" else _zipped(parts)
    types = parts["[Content_Types].xml"].decode()
    for n, (sheet, col) in enumerate([("Pivot", 7), ("Next", 9)], start=1):
        chart, drawing = f"xl/charts/chart{n}.xml", f"xl/drawings/drawing{n}.xml"
        parts[chart] = _chart(book, name)
        parts[drawing] = _drawing(n, col)
        parts[f"xl/drawings/_rels/drawing{n}.xml.rels"] = _RELS.replace(
            "</Relationships>",
            f'<Relationship Id="rId1" Type="{_REL}/chart" Target="../charts/chart{n}.xml"/>'
            "</Relationships>",
        ).encode()
        types = types.replace(
            "</Types>",
            f'<Override PartName="/{chart}" ContentType='
            '"application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>'
            f'<Override PartName="/{drawing}" ContentType='
            '"application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>',
        )
        part = _sheet_part(parts, sheet)
        rels = part.replace("worksheets/", "worksheets/_rels/") + ".rels"
        held = parts.get(rels, _RELS.encode()).decode()
        assert "/drawing" not in held, "a base whose sheet has a drawing already"
        parts[rels] = held.replace(
            "</Relationships>",
            f'<Relationship Id="rIdChartDrawing" Type="{_REL}/drawing" '
            f'Target="../drawings/drawing{n}.xml"/></Relationships>',
        ).encode()
        xml = parts[part].decode()
        if 'xmlns:r="' not in xml[: xml.index(">", xml.index("<worksheet"))]:
            xml = xml.replace("<worksheet ", f'<worksheet xmlns:r="{_REL}" ', 1)
        at = min(i for i in (xml.find("<legacyDrawing"), xml.find("<tableParts"),
                             xml.find("<extLst"), xml.find("</worksheet>")) if i >= 0)  # fmt: skip
        parts[part] = (xml[:at] + '<drawing r:id="rIdChartDrawing"/>' + xml[at:]).encode()
    parts["[Content_Types].xml"] = types.encode()
    return _zipped(parts)


def _formatted(data: bytes) -> bytes:
    """The table's values in the number format ``#,##0.00``, its cells and its field."""
    import xlio.edit

    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        table = "xl/pivotTables/pivotTable1.xml"
        stored = package.read(table)
        assert b' baseItem="0"/>' in stored
        package.set(table, stored.replace(b' baseItem="0"/>', b' baseItem="0" numFmtId="4"/>', 1))
        style = package.styles.cell_format(0, xlio.edit.Change(number_format="#,##0.00"))
        for row in range(5, 9):
            for column in range(2, 6):
                package.sheet("Pivot").set_style(row, column, style)
        package.save_to(out)
    return out.getvalue()


def _zipped(parts: dict[str, bytes]) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for name_, data in parts.items():
            z.writestr(name_, data)
    return out.getvalue()


def _whole(case: str) -> str:
    """The table's whole range."""
    import xlio

    with xlio.open(FILES / f"{BASES[CASES[case][0]]}.xlsx") as book:
        return next(t for t in book["Pivot"].pivot_tables if t.name == "PT").location.ref


def records(data: bytes) -> list[list[str]]:
    """As ``pivot_remove`` records, and each chart part whole."""
    out = pivot_remove.records(data)
    with zipfile.ZipFile(io.BytesIO(anonymous(data))) as z:
        for name in sorted(z.namelist()):
            if re.fullmatch(r"xl/charts/chart\d+\.xml", name):
                out.append(["chart", name, _one_line(z.read(name).decode())])
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    out: dict[str, list[dict[str, object]]] = {}
    for case, (_, what, _) in CASES.items():
        if what == "clear":
            out[case] = [{"op": "clear", "range": f"Pivot!{_whole(case)}", "what": "all"}]
        elif what == "rows":
            out[case] = [{"op": "delete", "range": "Pivot!1:20"}]
        else:
            out[case] = []
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook with a pivot table and two pivot charts of it, clear or delete "
        "the table's whole range, and save an .xlsx copy"
    )
    folder = out / f"{job_id}.bases"
    folder.mkdir(parents=True, exist_ok=True)
    paths = {}
    for k, (case, (name, _, active)) in enumerate(CASES.items()):
        paths[case] = folder / f"{case}.xlsx"
        paths[case].write_bytes(base(name, apply_job._name(k), active))
    return apply_job.write(job_id, out, purpose, _steps(), paths)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_chart_unlink.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (a table Excel",
        "  built, with two pivot charts of it added: capture/pivot_chart_unlink.py), saves it",
        "  unchanged, clears all over the table's whole range (clear) or deletes its rows",
        "  (delete), and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_chart_unlink.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_chart_unlink.tsv``."""
    method = (
        "each case's base (a table Excel for Windows built, with two pivot charts of it added: "
        "capture/pivot_chart_unlink.py) opened, saved unchanged, the table's whole range cleared "
        "(clear range) or its rows deleted (delete range, shift up) through AppleScript, and an "
        ".xlsx copy saved"
    )
    cases = list(CASES)

    def body(case: str) -> str:
        what = CASES[case][1]
        if what == "clear":
            return f'clear range range "{_whole(case)}" of worksheet "Pivot" of wb\n'
        if what == "rows":
            return 'delete range (range "1:20" of worksheet "Pivot" of wb) shift shift up\n'
        return ""

    return pivot_totals.mac_refreshes(
        SUITE,
        "capture/pivot_chart_unlink.py",
        cases,
        lambda case: base(
            CASES[case][0], f"xlio_{SUITE}_in{cases.index(case)}.xlsx", CASES[case][2]
        ),
        lambda _: None,
        method,
        records,
        body=body,
    )


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
