"""What Excel writes refreshing pivot tables with collapsed items among their column fields.

    uv run python -m capture.pivot_collapsed_columns write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_collapsed_columns read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_collapsed_columns mac                      # <suite>.tsv

Each case's base is a table of capture ``pivot_options`` (``tests/files/pivot_options/``: ``c1``,
Product on the rows, Region and Year on the columns, Sum of Amount; ``cc``, the same with Count and
Sum of Amount) or ``pivot_three_fields`` (``tests/files/pivot_three_fields/``: Size on the rows,
Region, Product and Channel on the columns, one data field or two, ``t1`` and ``t2``), with items
collapsed (``sd="0"``, as Collapse writes it): the first item of a column field (``one``), all of
them (``all``), of the outermost or of the next. Options: tabular form (``tab``, as
``capture/pivot_tabular.py`` writes it); the values field first or second among the column fields
(``first``, ``mid``; the column lines one until the refresh); the collapsed field without subtotals
(``none``), with two by function (``functions``); labels merged (``merge``) or repeated
(``repeat``). Some cases carry a format (a fill, as ``capture/pivot_formats.py`` writes its
templates): on labels of the collapsed item, of one shown, of a hidden field's item, of a data
field, or on the values of each. Each case is opened, its pivot table refreshed (on Windows by the
job's ``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case as
``capture/pivot_layout_options.py`` records it: the pivot parts, sheet ``Pivot``'s cells with their
formats, and its merged ranges.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import (
    apply_job,
    cli,
    pivot_formats,
    pivot_options,
    pivot_tabular,
    pivot_three_fields,
    pivot_totals,
)
from capture.pivot_formats import Area
from capture.pivot_layout_options import _FILL, records

SUITE = "pivot_collapsed_columns"
_V = 4294967294  # the values field, as a reference names it
_DAT = 'outline="0" collapsedLevelsAreSubtotals="1" fieldPosition="0"'
_LAB = 'dataOnly="0" labelOnly="1" outline="0" fieldPosition="0"'
_SEL = 'selected="0"'
_BASES = {
    "c1": pivot_options.FILES / "c1.xlsx",
    "cc": pivot_options.FILES / "cc.xlsx",
    "t1": pivot_three_fields.FILES / "columns_compact.before.xlsx",
    "t2": pivot_three_fields.FILES / "columns_two.before.xlsx",
}
# the first item of the outermost column field, East, is collapsed in every case with a format;
# 0 is Region, 2 is Year in c1 and cc
_AREAS: dict[str, Area] = {
    "lab_east": (_LAB, [(0, [0], "")]),
    "lab_west": (_LAB, [(0, [1], "")]),
    "lab_west_total": (_LAB, [(0, [1], 'defaultSubtotal="1"')]),
    "lab_east_total": (_LAB, [(0, [0], 'defaultSubtotal="1"')]),
    "lab_year": (_LAB, [(2, [0], "")]),
    "lab_east_year": (_LAB, [(0, [0], _SEL), (2, [0], "")]),
    "lab_v": (_LAB, [(_V, [1], "")]),
    "lab_east_v": (_LAB, [(_V, [1], ""), (0, [0], _SEL)]),
    "lab_west_v": (_LAB, [(_V, [1], ""), (0, [1], _SEL)]),
    "dat_east": (_DAT, [(0, [0], _SEL)]),
    "dat_year": (_DAT, [(2, [0], _SEL)]),
    "dat_v": (_DAT, [(_V, [1], _SEL)]),
    "dat_east_v": (_DAT, [(_V, [1], _SEL), (0, [0], _SEL)]),
    "dat_east_all_v": (_DAT, [(_V, None, _SEL), (0, [0], _SEL)]),
    "dat_east_year": (_DAT, [(0, [0], _SEL), (2, [0], _SEL)]),
    "dat_all": (_DAT, []),
    "grand": ('grandCol="1" outline="0" collapsedLevelsAreSubtotals="1" fieldPosition="0"', []),
}
_ONE, _ALL = ((0, "one"),), ((0, "all"),)
Case = tuple[str, tuple[tuple[int, str], ...], tuple[str, ...], str]
# case: (base, the fields collapsed, by their place among the fields, and how many items; the
# options; the format)
CASES: dict[str, Case] = {
    "c1_one": ("c1", _ONE, (), ""),
    "c1_all": ("c1", _ALL, (), ""),
    "c1_one_tab": ("c1", _ONE, ("tab",), ""),
    "c1_all_tab": ("c1", _ALL, ("tab",), ""),
    "c1_one_none": ("c1", _ONE, ("none",), ""),
    "c1_one_functions": ("c1", _ONE, ("functions",), ""),
    "c1_all_merge": ("c1", _ALL, ("merge", "tab"), ""),
    "c1_one_merge": ("c1", _ONE, ("merge", "tab"), ""),
    "c1_one_repeat": ("c1", _ONE, ("repeat", "tab"), ""),
    "cc_one": ("cc", _ONE, (), ""),
    "cc_all": ("cc", _ALL, (), ""),
    "cc_one_tab": ("cc", _ONE, ("tab",), ""),
    "cc_all_tab": ("cc", _ALL, ("tab",), ""),
    "cc_one_none": ("cc", _ONE, ("none",), ""),
    "cc_one_functions": ("cc", _ONE, ("functions",), ""),
    "cc_one_merge": ("cc", _ONE, ("merge", "tab"), ""),
    "cc_one_repeat": ("cc", _ONE, ("repeat", "tab"), ""),
    "cc_one_first": ("cc", _ONE, ("first",), ""),
    "cc_all_first": ("cc", _ALL, ("first",), ""),
    "cc_one_first_tab": ("cc", _ONE, ("first", "tab"), ""),
    "cc_one_mid": ("cc", _ONE, ("mid",), ""),
    "cc_all_mid": ("cc", _ALL, ("mid",), ""),
    "cc_one_mid_tab": ("cc", _ONE, ("mid", "tab"), ""),
    "t1_outer": ("t1", _ONE, (), ""),
    "t1_next": ("t1", ((1, "one"),), (), ""),
    "t1_next_all": ("t1", ((1, "all"),), (), ""),
    "t1_both_all": ("t1", ((0, "all"), (1, "all")), (), ""),
    "t1_next_tab": ("t1", ((1, "one"),), ("tab",), ""),
    "t2_outer": ("t2", _ONE, (), ""),
    "t2_next": ("t2", ((1, "one"),), (), ""),
    "t2_both_all": ("t2", ((0, "all"), (1, "all")), (), ""),
    "t2_next_tab": ("t2", ((1, "one"),), ("tab",), ""),
    "t2_outer_mid": ("t2", _ONE, ("mid",), ""),
    **{f"cc_{a}": ("cc", _ONE, (), a) for a in _AREAS},
    **{f"cc_{a}_tab": ("cc", _ONE, ("tab",), a)
       for a in ("lab_east", "lab_west", "lab_v", "lab_east_v", "dat_east", "dat_v", "dat_year")},
    **{f"cc_{a}_{v}": ("cc", _ONE, (v,), a) for v in ("first", "mid")
       for a in ("lab_east", "lab_v", "lab_east_v", "dat_east", "dat_v", "dat_east_v",
                 "dat_year")},
    **{f"cc_all_{a}": ("cc", _ALL, (), a) for a in ("lab_east", "lab_v", "dat_east", "dat_v")},
    **{f"c1_{a}": ("c1", _ONE, (), a)
       for a in ("lab_east", "lab_year", "lab_east_total", "dat_east", "dat_year")},
    **{f"c1_{a}_tab": ("c1", _ONE, ("tab",), a) for a in ("lab_east", "dat_east")},
    "t2_outer_lab": ("t2", _ONE, (), "lab_east"),
    "t2_outer_dat": ("t2", _ONE, (), "dat_east"),
    "t2_outer_dat_v": ("t2", _ONE, (), "dat_v"),
    "t2_outer_lab_v": ("t2", _ONE, (), "lab_v"),
}  # fmt: skip


def _nth_field(xml: str, k: int) -> re.Match[str]:
    """The table's ``k``-th pivot field, one with items."""
    pattern = r"<pivotField\b[^>]*?/>|<pivotField\b[^>]*>.*?</pivotField>"
    m = list(re.finditer(pattern, xml, re.S))[k]
    assert "<items" in m[0]
    return m


def _field(xml: str, k: int, how: str, options: tuple[str, ...]) -> str:
    """The ``k``-th field collapsed, its first item or all, with the options that are a field's."""
    m = _nth_field(xml, k)
    body, n = re.subn(r'<item x="(\d+)"/>', r'<item x="\1" sd="0"/>', m[0],
                      count=1 if how == "one" else 0)  # fmt: skip
    assert n
    if "none" in options:
        body = body.replace('<item t="default"/>', "")
        body = body.replace("<pivotField ", '<pivotField defaultSubtotal="0" ', 1)
    if "functions" in options:
        body = body.replace('<item t="default"/>', '<item t="sum"/><item t="max"/>')
        body = body.replace("<pivotField ", '<pivotField sumSubtotal="1" maxSubtotal="1" ', 1)
    body = re.sub(r'<items count="\d+"', f'<items count="{len(re.findall("<item ", body))}"', body)
    if "repeat" in options:
        body = body.replace("</pivotField>", f"{_FILL}</pivotField>")
    return xml[: m.start()] + body + xml[m.end() :]


def _patch(xml: str, fields: tuple[tuple[int, str], ...], options: tuple[str, ...]) -> str:
    for k, how in fields:
        xml = _field(xml, k, how, options)
    if "merge" in options:
        xml, n = re.subn(r' name="PT"', ' mergeItem="1" name="PT"', xml, count=1)
        assert n == 1
    if "first" in options or "mid" in options:
        m = re.search(r"<colFields\b[^>]*>(.*?)</colFields>", xml)
        assert m is not None
        placed = [f for f in re.findall(r"<field [^>]*/>", m[1]) if 'x="-2"' not in f]
        placed.insert(0 if "first" in options else 1, '<field x="-2"/>')
        xml = xml[: m.start(1)] + "".join(placed) + xml[m.end(1) :]
        xml, n = re.subn(r"<colItems\b.*?</colItems>", '<colItems count="1"><i/></colItems>', xml,
                         flags=re.S)  # fmt: skip
        assert n == 1
    return xml


def _base(case: str) -> bytes:
    base, fields, options, area = CASES[case]
    data = pivot_formats.template("compact", [("red", _AREAS[area])] if area else [], {},
                                  base=_BASES[base])  # fmt: skip
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                body = _patch(body.decode("utf-8"), fields, options).encode("utf-8")
            dst.writestr(info, body)
    data = out.getvalue()
    return pivot_tabular.tabular(data) if "tab" in options else data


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
        f"{SUITE}: open a workbook whose pivot table has collapsed column items, refresh the "
        "pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_collapsed_columns.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_collapsed_columns.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_collapsed_columns.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_collapsed_columns.tsv``."""
    method = (
        "each case's base (written by capture/pivot_collapsed_columns.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_collapsed_columns.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
