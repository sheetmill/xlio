"""What Excel formats refreshing pivot tables with the records and layouts Excel 2003 left.

    uv run python -m capture.pivot_old_formats write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_old_formats read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_old_formats mac                      # <suite>.tsv

Each case's base is a table of capture ``pivot_options`` (``tests/files/pivot_options/``) in
compact or tabular form, its style taken away:

- format records as Excel 2003 wrote them (``RECORDS``): a reference with every subtotal flag set
  (on the innermost and the outer field of each axis, selected or not, with and without a
  reference to the values field, beside a grand row, for values, labels and both), a solid
  differential fill with both colors (``fgColor`` and an automatic ``bgColor``), borders around
  values picked by items, an outer item's label, an alignment at the top right;
- ``classic_*``: the classic layout in compact and outline form, without column or row fields or
  without data fields, with a grand total caption;
- ``caption_*``: fields on every axis under captions of their own;
- ``version_*``: a table and cache last refreshed by Excel 2007, 2010 or 2013;
- ``folded_*``: an item in the middle collapsed;
- ``auto_*``: Excel 2003's table AutoFormats, without a style and with one.

Each case is opened, its pivot table refreshed (on Windows by the job's ``refresh_pivot``, an
operation listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case: the
pivot parts and sheet ``Pivot``'s cells, each cell's format and borders resolved.
"""

from __future__ import annotations

import io
import re
import zipfile
from collections.abc import Callable
from pathlib import Path

from capture import (
    apply_job,
    cli,
    pivot_formats,
    pivot_options,
    pivot_refresh,
    pivot_tabular,
    pivot_totals,
)

SUITE = "pivot_old_formats"
_ALL = " ".join(f'{name}Subtotal="1"' for name in (
    "default", "sum", "countA", "avg", "max", "min", "product", "count", "stdDev", "stdDevP",
    "var", "varP"))  # fmt: skip
_VALUES = 4294967294


def _ref(field: int, items: list[int] | None = None, *, chosen: bool = True,
         every: bool = False) -> str:  # fmt: skip
    body = "".join(f'<x v="{i}"/>' for i in items or ())
    return (f'<reference field="{field}" count="{len(items or ())}"'
            + ("" if chosen else ' selected="0"') + (f" {_ALL}" if every else "")
            + (f">{body}</reference>" if body else "/>"))  # fmt: skip


def _area(attributes: str, *references: str) -> str:
    inside = f'<references count="{len(references)}">{"".join(references)}</references>'
    head = f'<pivotArea {attributes} outline="0" fieldPosition="0"'
    return f"{head}>{inside}</pivotArea>" if references else f"{head}/>"


_KINDS = {"values": "", "labels": 'dataOnly="0" labelOnly="1"', "both": 'dataOnly="0"'}
_RED = "<dxf><fill><patternFill><bgColor rgb=\"FFFF0000\"/></patternFill></fill></dxf>"  # fmt: skip
_FILL = ('<dxf><fill><patternFill patternType="solid"><fgColor {0}/><bgColor {1}/></patternFill>'
         "</fill></dxf>")  # fmt: skip
_BOX = "<dxf><border>{}</border></dxf>"


def _sides(*names: str) -> str:
    return _BOX.format("".join(f'<{n} style="thin"><color indexed="64"/></{n}>' for n in names))


def _records() -> dict[str, tuple[str, list[tuple[str, str]]]]:
    """case: (its base, its records' areas and differential formats, the last drawn first)."""
    out: dict[str, tuple[str, list[tuple[str, str]]]] = {}
    for base in ("r1", "rc"):  # rows Region, Product; columns Year, with two data fields in rc
        for kind, attributes in _KINDS.items():
            for chosen in (True, False):
                for name, field in (("outer", 0), ("inner", 1), ("column", 2)):
                    case = f"{base}_{name}_{kind}_{'on' if chosen else 'off'}"
                    refs = [_ref(field, chosen=chosen, every=True)]
                    out[case] = (base, [(_area(attributes, *refs), _RED)])
        one = _area("", _ref(0, [1], chosen=False, every=True))
        out[f"{base}_outer_item"] = (base, [(one, _RED)])
        two = _area("", _ref(0, [1], chosen=False), _ref(1, chosen=False, every=True))
        out[f"{base}_inner_of_item"] = (base, [(two, _RED)])
        three = _area("", _ref(0, [1], chosen=False, every=True), _ref(1, [0], chosen=False))
        out[f"{base}_outer_flags_inner_item"] = (base, [(three, _RED)])
        grand = _area('field="2" grandRow="1" axis="axisCol"', _ref(2, chosen=False, every=True))
        out[f"{base}_column_grand"] = (base, [(grand, _RED)])
        both = _area('dataOnly="0" grandRow="1"', _ref(0, every=True))
        out[f"{base}_outer_grand"] = (base, [(both, _RED)])
    for kind, attributes in _KINDS.items():
        for name, flags in (("plain", False), ("flags", True)):
            refs = [_ref(_VALUES, [1], chosen=False), _ref(2, chosen=False, every=flags)]
            out[f"rc_data_{name}_{kind}"] = ("rc", [(_area(attributes, *refs), _RED)])
    refs = [_ref(_VALUES, [1], chosen=False), _ref(2, chosen=False, every=True)]
    grand = _area('field="2" grandRow="1" axis="axisCol"', *refs)
    out["rc_data_flags_grand"] = ("rc", [(grand, _RED)])
    refs = [_ref(_VALUES, [0], chosen=False), _ref(0, chosen=False, every=True)]
    out["rc_data_flags_outer"] = ("rc", [(_area("", *refs), _RED)])
    for base in ("cc", "c1"):  # rows Product; columns Region, Year, two data fields and one
        for kind, attributes in _KINDS.items():
            for name, field in (("outer", 0), ("inner", 2)):
                flagged = _area(attributes, _ref(field, chosen=False, every=True))
                out[f"{base}_{name}_{kind}"] = (base, [(flagged, _RED)])
    values = _area("", _ref(1, [0, 2], chosen=False))
    button = _area('dataOnly="0" labelOnly="1"', _ref(1, [0]))
    for name, colors in (("automatic", ('indexed="22"', 'indexed="64"')),
                         ("rgb_automatic", ('rgb="FF00FF00"', 'indexed="64"')),
                         ("theme_automatic", ('theme="4"', 'indexed="64"')),
                         ("window", ('indexed="22"', 'indexed="65"')),
                         ("two", ('indexed="22"', 'indexed="13"')),
                         ("from_automatic", ('indexed="64"', 'indexed="22"'))):  # fmt: skip
        out[f"fill_{name}"] = ("r1", [(values, _FILL.format(*colors)),
                                      (button, _FILL.format(*colors))])  # fmt: skip
    box = ("left", "right", "top", "bottom")
    every = _area("", _ref(1, [0, 1, 2, 3], chosen=False))
    out["border_items"] = ("r1", [(every, _sides(*box))])
    out["border_some"] = ("r1", [(values, _sides(*box))])
    grand = _area('dataOnly="0" grandRow="1"')
    out["border_grand"] = ("r1", [(grand, _sides("right", "top", "bottom"))])
    out["label_outer"] = ("r1", [(_area('dataOnly="0" labelOnly="1"', _ref(0, [0])), _RED)])
    out["label_column"] = ("rc", [(_area('dataOnly="0" labelOnly="1"', _ref(2, [0])), _RED)])
    center = '<dxf><alignment horizontal="center" readingOrder="0"/></dxf>'
    out["top_right"] = ("r1", [(_area('type="topRight" dataOnly="0" labelOnly="1"'), center)])
    return out


RECORDS = _records()


def _attribute(element: str, name: str, value: str | None) -> str:
    element = re.sub(rf'\s{name}="[^"]*"', "", element, count=1)
    return element if value is None else re.sub(r"^<(\w+)", rf'<\1 {name}="{value}"', element)


Change = Callable[[str], str]


def _table(**attributes: str | None) -> Change:
    def change(xml: str) -> str:
        head = re.search(r"<pivotTableDefinition\b[^>]*>", xml)
        assert head is not None
        new = head[0]
        for name, value in attributes.items():
            new = _attribute(new, name, value)
        return xml.replace(head[0], new, 1)

    return change


def _without(*tags: str) -> Change:
    """The table without these fields or values: refreshed, Excel lays out what is left."""

    def change(xml: str) -> str:
        for tag in tags:
            xml = re.sub(rf"<{tag}\b.*?</{tag}>", "", xml, flags=re.S)
            axis = {"rowFields": "axisRow", "colFields": "axisCol"}.get(tag)
            if axis is not None:
                items = "rowItems" if axis == "axisRow" else "colItems"
                xml = re.sub(rf'(<pivotField\b[^>]*?)\saxis="{axis}"', r"\1", xml)
                xml = re.sub(rf"<{items}\b.*?</{items}>",
                             f'<{items} count="1"><i/></{items}>', xml, flags=re.S)  # fmt: skip
            else:
                xml = re.sub(r'(<pivotField\b[^>]*?)\sdataField="1"', r"\1", xml)
        return xml

    return change


def _folded(xml: str) -> str:
    """Region's second item collapsed."""
    field = re.search(r"<pivotField\b[^>]*axisRow[^>]*>.*?</pivotField>", xml, re.S)
    assert field is not None
    return xml.replace(field[0], re.sub(r'<item x="1"/>', '<item sd="0" x="1"/>', field[0]), 1)


def _version(number: str) -> Change:
    return _table(updatedVersion=number, createdVersion=number)


def _auto(number: int) -> Change:
    on = dict.fromkeys((f"apply{n}Formats" for n in (
        "Number", "Border", "Font", "Pattern", "Alignment", "WidthHeight")), "1")  # fmt: skip
    return _table(useAutoFormatting="1", autoFormatId=str(number), **on)


def _captioned(xml: str) -> str:
    """Each field on an axis under a caption of its own."""
    count = iter(range(1, 9))
    return re.sub(r'<pivotField (?=[^>]*\baxis=)', lambda _: (
        f'<pivotField name="Caption {next(count)}" '), xml)  # fmt: skip


# case: (its base, tabular, with its style, changes)
LAYOUTS: dict[str, tuple[str, bool, bool, list[Change]]] = {
    "classic_compact_rows": ("r1", False, False, [
        _table(gridDropZones="1"), _without("colFields")]),
    "classic_compact_rows_two": ("rc", False, False, [
        _table(gridDropZones="1"), _without("colFields")]),
    "classic_compact_columns": ("r1", False, False, [
        _table(gridDropZones="1"), _without("rowFields")]),
    "classic_columns_two": ("rc", True, False, [_table(gridDropZones="1"),
                                                _without("rowFields")]),
    "classic_style": ("r1", True, True, [_table(gridDropZones="1"), _without("colFields")]),
    "classic_style_two": ("rc", True, True, [_table(gridDropZones="1"), _without("colFields")]),
    "classic_caption": ("r1", True, False, [
        _table(gridDropZones="1", grandTotalCaption="All of it"), _without("rowFields")]),
    "classic_value_alone": ("r1", True, False, [
        _table(gridDropZones="1"), _without("rowFields", "colFields")]),
    "classic_no_data": ("r1", True, False, [_table(gridDropZones="1"), _without("dataFields")]),
    "classic_no_data_rows": ("r1", True, False, [
        _table(gridDropZones="1"), _without("dataFields", "colFields")]),
    "classic_no_data_columns": ("r1", True, False, [
        _table(gridDropZones="1"), _without("dataFields", "rowFields")]),
    "caption_tabular": ("r1", True, True, [_captioned]),
    "caption_classic": ("rc", True, False, [_table(gridDropZones="1"), _captioned]),
    "caption_page": ("../pivot_pages/page_col.before", True, True, [_captioned]),
    "version_3": ("r1", True, False, [_version("3")]),
    "version_4": ("r1", False, True, [_version("4")]),
    "version_6": ("r1", True, False, [_version("6")]),
    "folded_compact": ("r1", False, False, [_folded]),
    "folded_tabular": ("r1", True, False, [_folded]),
    **{f"auto_{n}": ("r1", True, False, [_auto(n)]) for n in (1, 3, 4, 14, 15, 16)},
    "auto_3_two": ("rc", True, False, [_auto(3)]),
    "auto_3_style": ("r1", True, True, [_auto(3)]),
}  # fmt: skip
CASES = [*RECORDS, *(f"tab_{case}" for case in RECORDS if not case.startswith("fill")), *LAYOUTS]


def _base(case: str) -> bytes:
    records: list[tuple[str, str]] = []
    changes: list[Change] = []
    if case in LAYOUTS:
        base, tabular, styled, changes = LAYOUTS[case]
    else:
        tabular, styled = case.startswith("tab_"), False
        base, records = RECORDS[case.removeprefix("tab_")]
    data = (pivot_options.FILES / f"{base}.xlsx").read_bytes()
    if tabular:
        data = pivot_tabular.tabular(data)
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                xml = body.decode("utf-8")
                if not styled:
                    xml = re.sub(r'(<pivotTableStyleInfo\b[^>]*?)\sname="[^"]*"', r"\1", xml)
                for change in changes:
                    xml = change(xml)
                if records:
                    made = "".join(f'<format dxfId="{k}">{area}</format>'
                                   for k, (area, _) in enumerate(records))  # fmt: skip
                    made = f'<formats count="{len(records)}">{made}</formats>'
                    xml = xml.replace("</dataFields>", f"</dataFields>{made}")
                body = xml.encode("utf-8")
            elif info.filename == "xl/styles.xml" and records:
                dxfs = "".join(dxf for _, dxf in records)
                dxfs = f'<dxfs count="{len(records)}">{dxfs}</dxfs>'
                body = body.replace(b'<dxfs count="0"/>', dxfs.encode())
            elif case.startswith("version_") and "CacheDefinition" in info.filename and (
                info.filename.endswith(".xml")
            ):  # fmt: skip
                number = case.removeprefix("version_")
                body = re.sub(rb'((?:created|refreshed)Version)="\d+"',
                              rb'\1="' + number.encode() + b'"', body)  # fmt: skip
            dst.writestr(info, body)
    return out.getvalue()


def records(data: bytes) -> list[list[str]]:
    """The pivot table and cache parts and sheet ``Pivot``'s cells, formats resolved.

    A cell's font and fill are left empty where they are the workbook's first font and no fill,
    its border's empty sides left out.
    """
    parts = [r for r in pivot_refresh.records(data) if r[0] != "cell"]
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        first = re.search(r"<font>.*?</font>", z.read("xl/styles.xml").decode("utf-8"), re.S)
    font = "" if first is None else first[0]
    return parts + [short(r, font) for r in pivot_formats.bordered(data)]


def short(row: list[str], font: str) -> list[str]:
    """A cell's row without what most cells share: the first font, no fill, empty sides."""
    row = ["" if x in (font, '<fill><patternFill patternType="none"/></fill>') else x for x in row]
    plain = re.sub(r"<(left|right|top|bottom|diagonal)/>", "", row[-1])
    return [*row[:-1], "" if plain == "<border></border>" else plain]


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: [{"op": "refresh_pivot", "pivot": "PT"}] for case in CASES}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose pivot table holds formats and settings of older Excel "
        "versions, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_old_formats.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_old_formats.py from a table Excel built), refreshes the pivot table",
        "  (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_old_formats.py", method, job, result, _steps(),
                          records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_old_formats.tsv``."""
    method = (
        "each case's base (written by capture/pivot_old_formats.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_old_formats.py", CASES, _base,
                                      lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
