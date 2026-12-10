"""What Excel writes refreshing a grouped pivot table whose source no longer fits the grouping.

    uv run python -m capture.pivot_group_changes write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_group_changes read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_group_changes mac                      # <suite>.tsv
    uv run python -m capture.pivot_group_changes mac_group                # the *_blank.* bases

Each case's base is a grouped table: Excel's own (``tests/files/pivot_group``) or one
``xlio.edit.Sheet.add_pivot_table`` wrote (``tests/files/pivot_ungrouped``), with the groups on
each axis, beside other fields, formats, hidden, collapsed and sorted items, and dates grouped by
hand (``by_hand``). One cell of the grouped column is changed in the base's file (``CHANGES``): a
blank, a text, a logical, an error or a number shown as one arrives, or a date of a group leaves.
The ``blank_*`` cases' bases have a blank in the column as Excel for Mac groups it (``mac_group``:
``group`` through AppleScript over ``tests/files/pivot_ungrouped/<name>.plain.xlsx``); it stays,
goes, or another value joins it. The ``filter_*`` cases change nothing: a filter by value on a
grouped field or on the one it groups, as Excel for Windows wrote it
(``tests/files/pivot_ungrouped/filter_*``), with its ``measureFilter`` mark and without. Then the
table is refreshed: on Windows by the job's ``refresh_pivot``, on the Mac through AppleScript.
Recorded per case: the pivot parts and the ``Pivot`` sheet's cells, as
``capture/pivot_formats_drawn.py`` records them.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_formats, pivot_formats_drawn, pivot_totals
from capture.excel import refuse_open_workbooks
from capture.fixtures import strip
from capture.pivot_load import anonymous
from capture.probe import CONTAINER
from capture.text_entry import _osascript, _quoted

SUITE = "pivot_group_changes"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files"
_TABLE = "xl/pivotTables/pivotTable1.xml"
_SHEET = "xl/worksheets/sheet1.xml"
# a change: the cell's attributes past its reference ("s": the style it has), its content
CHANGES: dict[str, tuple[str, str]] = {
    "blank": ("s", ""),
    "text": ('s t="inlineStr"', "<is><t>none</t></is>"),
    "logical": ('s t="b"', "<v>1</v>"),
    "error": ('s t="e"', "<v>#N/A</v>"),
    "plain": ("", "<v>45400</v>"),  # a number, shown as one
    "left": ("s", "<v>45351</v>"),  # 2024-02-29, another record's date
    "joined": ("s", "<v>7</v>"),  # another record's number
}
_HALVES = ("red", "yellow", "bold", "blue")  # the formats' looks
_LABEL = 'dataOnly="0" labelOnly="1" fieldPosition="0"'


def _formatted(xml: str) -> str:
    """Formats on a year's label, on a region's, on a region's values in a year, on the total."""
    areas: list[pivot_formats.Area] = [
        (_LABEL, [(4, [1], "")]),
        (_LABEL, [(4, [2], 'selected="0"'), (2, [0], "")]),
        ('outline="0" fieldPosition="0"', [(2, [1], "")]),
        ('grandRow="1" outline="0" fieldPosition="0"', []),
    ]
    records = "".join(f'<format dxfId="{k}">{pivot_formats.area(a)}</format>'
                      for k, a in enumerate(areas))  # fmt: skip
    return xml.replace("</dataFields>", f'</dataFields><formats count="{len(areas)}">{records}'
                       "</formats>")  # fmt: skip


def _field(xml: str, at: int, old: str, new: str) -> str:
    m = list(re.finditer(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", xml, re.S))[at]
    element = m[0].replace(old, new, 1)
    if element == m[0]:
        raise ValueError(f"field {at} has no {old}")
    return xml[: m.start()] + element + xml[m.end() :]


# a variant: (the file under pivot_ungrouped, what its table part changes)
_VARIANTS = {
    "formats": ("outside", _formatted),
    "hidden": ("outside", lambda x: _field(x, 4, '<item x="1"/>', '<item h="1" x="1"/>')),
    "region_hidden": ("outside", lambda x: _field(x, 2, '<item x="0"/>', '<item h="1" x="0"/>')),
    "collapsed": ("outside", lambda x: _field(x, 4, '<item x="2"/>', '<item sd="0" x="2"/>')),
    "sorted": ("outside", lambda x: _field(x, 4, " showAll=", ' sortType="descending" showAll=')),
    "numbers_sorted": ("numbers_inside", lambda x: _field(
        x, 1, " showAll=", ' sortType="descending" showAll=')),
}  # fmt: skip
_BASES = {  # base: the grouped column's cell changed
    **dict.fromkeys(("auto", "dates_ymq", "dates_7"), "A6"),
    "numbers_10": "B6",
    **dict.fromkeys(("columns", "inside", "outside", "around", "with_base", "with_base_columns",
                     "page", "page_alone", "two_values", "two_values_alone", "values_rows",
                     "tabular", "outline", "two_fields", "two_pages", "two_pages_last"), "A6"),
    **dict.fromkeys(("numbers_inside", "numbers_columns", "numbers_page"), "B6"),
    **dict.fromkeys(("by_hand", "by_hand_alone"), "A5"),
}  # fmt: skip
_BASES.update({v: _BASES[name] for v, (name, _) in _VARIANTS.items()})
_FILTERS = ("years", "quarters", "date", "numbers", "item")


GROUPED = {  # base: (the plain table, the AppleScript grouping it at its first item)
    "blank_months": ("dates_blank", "periods {false, false, false, false, true, false, true}"),
    "blank_days": ("dates_blank", "by 7 periods {false, false, false, true, false, false, false}"),
    "blank_numbers": ("numbers_blank", "by 10"),
}


def _cases() -> dict[str, tuple[str, str, str]]:
    """case: (its base, the cell changed, the change)"""
    out = {}
    for base in ("auto", "dates_ymq", "numbers_10"):
        for change in ("blank", "text", "logical", "error", "plain"):
            if (base, change) != ("numbers_10", "plain"):
                out[f"{base}_{change}"] = (base, _BASES[base], change)
    for base, cell in _BASES.items():
        if base.startswith("by_hand"):
            for change in ("left", "text"):
                out[f"{base}_{change}"] = (base, cell, change)
        elif f"{base}_text" not in out:
            out[f"{base}_text"] = (base, cell, "text")
    for change in ("text", "blank", "left"):  # at a date in no group
        out[f"by_hand_other_{change}"] = ("by_hand", "A2", change)
    for base in GROUPED:
        column, date = ("B", "joined") if base == "blank_numbers" else ("A", "left")
        out[f"{base}_same"] = (base, "", "")
        out[f"{base}_gone"] = (base, f"{column}6", date)
        out[f"{base}_second"] = (base, f"{column}7", "blank")
        out[f"{base}_text"] = (base, f"{column}7", "text")
    out["two_fields_numbers"] = ("two_fields", "B6", "text")
    out["with_base_blank"] = ("with_base", "A6", "blank")
    out["values_rows_blank"] = ("values_rows", "A6", "blank")
    for name in _FILTERS:
        out[f"filter_{name}"] = (f"filter_{name}", "", "")
        out[f"filter_{name}_bare"] = (f"filter_{name}", "", "bare")
    return out


CASES = _cases()


def _changed(xml: str, cell: str, change: str) -> str:
    attributes, body = CHANGES[change]
    m = re.search(rf'<c r="{cell}"([^>]*?)(?:/>|>.*?</c>)', xml, re.S)
    if m is None:  # a blank without a format, which Excel leaves out: put after column A's
        left = re.escape(f"A{cell[1:]}")
        made, n = re.subn(rf'(<c r="{left}"[^>]*?(?:/>|>.*?</c>))', rf'\1<c r="{cell}"/>', xml,
                          count=1, flags=re.S)  # fmt: skip
        if not n or cell.startswith("A"):
            raise ValueError(f"no cell {cell}")
        return _changed(made, cell, change)
    style = re.search(r'\ss="\d+"', m[1])
    attributes = attributes.replace("s", style[0].strip() if style else "", 1).strip()
    head = f'<c r="{cell}"{" " if attributes else ""}{attributes}'
    new = f"{head}>{body}</c>" if body else f"{head}/>"
    return xml[: m.start()] + new + xml[m.end() :]


def _base(case: str) -> bytes:
    base, cell, change = CASES[case]
    name, edit = _VARIANTS.get(base, (base, None))
    path = FILES / "pivot_group" / f"{name}.grouped.xlsx"
    if not path.exists():
        path = FILES / "pivot_ungrouped" / f"{name}.xlsx"
    out = io.BytesIO()
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename == _TABLE and edit is not None:
                body = edit(body.decode("utf-8")).encode("utf-8")
            elif info.filename == _TABLE and change == "bare":
                body = body.replace(b' measureFilter="1"', b"")
            elif info.filename == _SHEET and cell:
                body = _changed(body.decode("utf-8"), cell, change).encode("utf-8")
            elif info.filename == "xl/styles.xml" and base == "formats":
                dxfs = "".join(map(pivot_formats.dxf, _HALVES))
                made = f'<dxfs count="{len(_HALVES)}">{dxfs}</dxfs><tableStyles'
                body = body.replace(b"<tableStyles", made.encode(), 1)
            dst.writestr(info, body)
    return out.getvalue()


def records(data: bytes) -> list[list[str]]:
    return pivot_formats_drawn.records(data)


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
        f"{SUITE}: open a workbook with a grouped pivot table, one value of its source changed, "
        "refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_group_changes.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_group_changes.py from a grouped table, a value of its source changed),",
        "  refreshes the pivot table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_group_changes.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac_group() -> None:
    """The bases Excel for Mac groups: ``tests/files/pivot_ungrouped/blank_*.xlsx``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    folder = FILES / "pivot_ungrouped"
    for base, (plain, call) in GROUPED.items():
        src, out = CONTAINER / f"xlio_{base}.xlsx", CONTAINER / f"xlio_{base}_g.xlsx"
        src.write_bytes((folder / f"{plain}.plain.xlsx").read_bytes())
        out.unlink(missing_ok=True)
        try:
            for script in (
                "set display alerts to false\n"
                f"open workbook workbook file name {_quoted(str(src))}\ndelay 1",
                'set cellRef to range "A4" of worksheet "Pivot" of active workbook\n'
                f"group cellRef {call}\nsave workbook as active workbook filename "
                f"{_quoted(str(out))} file format workbook normal file format",
            ):
                done = _osascript(f'tell application "Microsoft Excel"\n{script}\nend tell')
                if done.returncode:
                    print(base, done.stderr.strip())
                    break
            else:
                (folder / f"{base}.xlsx").write_bytes(strip(anonymous(out.read_bytes())))
                print(base, "grouped")
        finally:
            _osascript('tell application "Microsoft Excel"\n'
                       + "".join(f"if exists workbook {_quoted(p.name)} then close workbook "
                                 f"{_quoted(p.name)} saving no\n" for p in (src, out))
                       + "set display alerts to true\nend tell")  # fmt: skip
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_group_changes.tsv``."""
    method = (
        "each case's base (written by capture/pivot_group_changes.py from a grouped table, a "
        "value of its source changed) opened, the pivot table refreshed through AppleScript "
        "(refresh table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(
        SUITE, "capture/pivot_group_changes.py", list(CASES), _base, lambda _: None, method,
        records, table='"PT"',
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "mac_group": (mac_group, [], "group the blank_* bases in Excel for Mac"),
    })  # fmt: skip
