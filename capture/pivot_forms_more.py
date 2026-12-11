"""What Excel writes refreshing pivot tables with row fields in different forms or collapsed column
items, beside settings the captures ``pivot_mixed_forms`` and ``pivot_collapsed_columns`` leave out.

    uv run python -m capture.pivot_forms_more write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_forms_more read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_forms_more mac                      # <suite>.tsv

The bases and their changes are those captures' (``capture/pivot_mixed_forms.py``,
``capture/pivot_collapsed_columns.py``). Row fields in different forms: with the values field on the
rows, first, between or last (``v0``, ``v1``, ``v2``, its form the table's); with the outer fields'
subtotals by one function or two (``sum``, ``sum_max``); with a blank line after each item
(``blank``); with a format (a fill) on an item's label or values, a subtotal's, or every value.
Collapsed column items: with a format that names every item of a field hidden under one, its labels
or its values, or the collapsed item or a data field with the totals of collapsed levels not asked
for. Each case is opened, its pivot table refreshed (on Windows by the job's ``refresh_pivot``, an
operation listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case as
``capture/pivot_layout_options.py`` records it: the pivot parts, sheet ``Pivot``'s cells with their
formats, and its merged ranges.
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
    pivot_collapsed_columns,
    pivot_formats,
    pivot_mixed_forms,
    pivot_totals,
)
from capture.pivot_collapsed_columns import _DAT, _LAB, _SEL, _V
from capture.pivot_formats import Area
from capture.pivot_layout_options import records

SUITE = "pivot_forms_more"
_PLAIN = 'outline="0" fieldPosition="0"'
_ROWS = 'dataOnly="0" labelOnly="1" fieldPosition="0"'
_TOTALS = 'collapsedLevelsAreSubtotals="1" fieldPosition="0"'
_DEFAULT = 'defaultSubtotal="1"'
_AREAS: dict[str, Area] = {
    "lab_outer": (_ROWS, [(0, [0], "")]),
    "lab_next": (_ROWS, [(1, [0], "")]),
    "lab_outer_next": (_ROWS, [(0, [0], _SEL), (1, [0], "")]),
    "lab_total": (_ROWS, [(0, [0], _DEFAULT)]),
    "dat_outer": (_TOTALS, [(0, [0], "")]),
    "dat_next": (_TOTALS, [(1, [0], "")]),
    "dat_outer_next": (_TOTALS, [(0, [0], _SEL), (1, [0], "")]),
    "dat_total": (_PLAIN, [(0, [0], _DEFAULT)]),
    "dat_all": ('outline="0" ' + _TOTALS, []),
}
# case: (base, the row fields' forms, options, the format)
MIXED: dict[str, tuple[str, str, tuple[str, ...], str]] = {
    **{f"rc_{f}_{v}": ("rc", f, (v,), "") for f in ("ct", "tc") for v in ("v0", "v1", "v2")},
    **{f"r1_{f}_{o}": ("r1", f, (o,), "") for f in ("ct", "tc")
       for o in ("sum", "sum_max", "blank")},
    **{f"t_{f}_{o}": ("t", f, (o,), "") for f in ("tct", "ctc", "toc")
       for o in ("sum", "blank", "repeat", "merge")},
    **{f"r1_{f}_{a}": ("r1", f, (), a) for f in ("ct", "tc") for a in _AREAS},
    **{f"t_tct_{a}": ("t", "tct", (), a) for a in _AREAS},
}  # fmt: skip
_HIDDEN: dict[str, Area] = {
    "lab_year_all": (_LAB, [(2, None, "")]),
    "lab_year_v": (_LAB, [(_V, [1], ""), (2, [0], _SEL)]),
    "lab_v_all": (_LAB, [(_V, None, "")]),
    "dat_year_all": (_DAT, [(2, None, _SEL)]),
    "dat_region_all": (_DAT, [(0, None, _SEL)]),
    "plain_east": (_PLAIN, [(0, [0], "")]),
    "plain_year": (_PLAIN, [(2, [0], "")]),
    "plain_year_all": (_PLAIN, [(2, None, "")]),
    "plain_v": (_PLAIN, [(_V, [1], "")]),
    "plain_east_v": (_PLAIN, [(_V, [1], ""), (0, [0], _SEL)]),
    "plain_east_total": (_PLAIN, [(0, [0], _DEFAULT)]),
}
COLLAPSED: dict[str, tuple[str, str]] = {
    f"{b}_{a}": (b, a) for b in ("cc", "c1", "mid") for a in _HIDDEN if b != "c1" or "_v" not in a
}
CASES = [*MIXED, *COLLAPSED]


def _values_on_rows(xml: str, place: int) -> str:
    """The values field among the row fields, at ``place`` (the row lines one until a refresh)."""
    m = re.search(r"<rowFields\b[^>]*>(.*?)</rowFields>", xml)
    assert m is not None
    rows = re.findall(r"<field [^>]*/>", m[1])
    rows.insert(place, '<field x="-2"/>')
    xml = xml.replace(m[0], f'<rowFields count="{len(rows)}">{"".join(rows)}</rowFields>')
    cols = re.search(r"<colFields\b[^>]*>(.*?)</colFields>", xml)
    assert cols is not None
    left = [f for f in re.findall(r"<field [^>]*/>", cols[1]) if 'x="-2"' not in f]
    xml = xml.replace(cols[0], f'<colFields count="{len(left)}">{"".join(left)}</colFields>')
    for tag in ("row", "col"):
        xml = re.sub(rf"<{tag}Items\b.*?</{tag}Items>",
                     f'<{tag}Items count="1"><i/></{tag}Items>', xml, flags=re.S)  # fmt: skip
    return xml.replace(' name="PT"', ' dataOnRows="1" name="PT"', 1)


def _settings(xml: str, options: tuple[str, ...]) -> str:
    """The outer row fields' subtotals by function, or a blank line after their items."""
    fields = list(pivot_mixed_forms._FIELD.finditer(xml))
    rows = [m for m in fields if 'axis="axisRow"' in m[0]][:-1]
    for m in reversed(rows):
        body = m[0]
        if "blank" in options:
            body = body.replace("<pivotField ", '<pivotField insertBlankRow="1" ', 1)
        for option, kinds in (("sum", ("sum",)), ("sum_max", ("sum", "max"))):
            if option in options:
                flags = " ".join(f'{k}Subtotal="1"' for k in kinds)
                body = body.replace("<pivotField ", f"<pivotField {flags} ", 1)
                items = "".join(f'<item t="{k}"/>' for k in kinds)
                body = body.replace('<item t="default"/>', items)
                count = len(re.findall("<item ", body))
                body = re.sub(r'<items count="\d+"', f'<items count="{count}"', body)
        xml = xml[: m.start()] + body + xml[m.end() :]
    return xml


def _changed(data: bytes, change: Callable[[str], str]) -> bytes:
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                body = change(body.decode("utf-8")).encode("utf-8")
            dst.writestr(info, body)
    return out.getvalue()


def _base(case: str) -> bytes:
    if case in COLLAPSED:
        name, area = COLLAPSED[case]
        path = pivot_collapsed_columns._BASES["cc" if name == "mid" else name]
        options = ("mid",) if name == "mid" else ()
        data = pivot_formats.template("compact", [("red", _HIDDEN[area])], {}, base=path)
        one = pivot_collapsed_columns._ONE
        return _changed(data, lambda x: pivot_collapsed_columns._patch(x, one, options))
    name, forms, options, area = MIXED[case]
    path = pivot_mixed_forms._BASES[name]
    given = [("red", _AREAS[area])] if area else []

    def change(xml: str) -> str:
        xml = pivot_mixed_forms._mixed(xml, forms, options)
        xml = _settings(xml, options)
        place = next((int(o[1]) for o in options if re.fullmatch(r"v\d", o)), None)
        return xml if place is None else _values_on_rows(xml, place)

    return _changed(pivot_formats.template("compact", given, {}, base=path), change)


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
        f"{SUITE}: open a workbook whose pivot table mixes row forms or has a collapsed column "
        "item, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_forms_more.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_forms_more.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_forms_more.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_forms_more.tsv``."""
    method = (
        "each case's base (written by capture/pivot_forms_more.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_forms_more.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
