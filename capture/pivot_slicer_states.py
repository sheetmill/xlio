"""What Excel writes refreshing pivot tables whose slicers and timelines hold other states.

    uv run python -m capture.pivot_slicer_states write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_slicer_states read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_slicer_states mac                      # <suite>.tsv

Most cases are a table Excel built for capture ``pivot_slicers``
(``tests/files/pivot_slicers/<base>.before.xlsx``) with its parts edited: a choice in the slicer
cache the table does not hold, or the other way round, a slicer or timeline connected to a second
table or to none, the sort and cross-filter options. The other cases (``BUILT``) are built as
``capture/pivot_slicers.py`` builds its own (kept stripped as
``tests/files/pivot_slicer_states/<case>.before.xlsx``): a slicer over texts with marks and
accents and errors, over names of months, over names of days among other texts, and over values
whose least or only one of its kind leaves. The changed source is copied over the pivot's source,
``PT`` refreshed and an ``.xlsx`` copy saved, on Windows by a job, on the Mac through
AppleScript, and recorded, as in ``capture/pivot_slicers.py``.
"""

from __future__ import annotations

import io
import re
import zipfile
from collections.abc import Callable
from pathlib import Path
from typing import Any

from capture import apply_job, cli, pivot_refresh, pivot_slicers, pivot_totals
from capture.fixtures import strip
from capture.pivot_load import anonymous
from capture.pivot_refresh import D, Err
from capture.pivot_slicers import _slicer

SUITE = "pivot_slicer_states"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
EAST, NORTH, SOUTH, WEST = 1, 2, 3, 0  # the items' places among the Region field's shared items
CHERRY, BANANA = 4, 2  # the Product field's
PIVOT, COPY = 3, 4  # the sheets' ids
Parts = dict[str, str]
Edit = Callable[[Parts], None]


def _sub(parts: Parts, name: str, pattern: str, new: str | Callable[[re.Match[str]], str]) -> None:
    text, n = re.subn(pattern, new, parts[name], count=1, flags=re.S)
    if n != 1:
        raise ValueError(f"{name}: {pattern!r} not found")
    parts[name] = text


def _part(parts: Parts, folder: str, name: str) -> str:
    named = f' name="{name}"'
    return next(p for p, text in parts.items() if p.startswith(f"xl/{folder}/") and named in text)


def _choose(slicer: str, *items: int) -> Edit:
    """The slicer cache's items chosen: ``items`` alone."""

    def edit(parts: Parts) -> None:
        part = _part(parts, "slicerCaches", slicer)
        parts[part] = re.sub(
            r'<i x="(\d+)"( s="1")?',
            lambda m: f'<i x="{m[1]}"' + (' s="1"' if int(m[1]) in items else ""), parts[part],
        )  # fmt: skip

    return edit


def _option(slicer: str, **attributes: str) -> Edit:
    def edit(parts: Parts) -> None:
        part = _part(parts, "slicerCaches", slicer)
        given = "".join(f' {k}="{v}"' for k, v in attributes.items())
        _sub(parts, part, r'(<tabular pivotCacheId="\d+")', rf"\1{given}")

    return edit


def _connect(folder: str, cache: str, *tables: tuple[int, str]) -> Edit:
    """The cache connected to ``tables`` (sheet id, name) alone."""

    def edit(parts: Parts) -> None:
        body = "".join(f'<pivotTable tabId="{t}" name="{n}"/>' for t, n in tables)
        new = f"<pivotTables>{body}</pivotTables>" if tables else ""
        _sub(parts, _part(parts, folder, cache), r"<pivotTables>.*?</pivotTables>", new)

    return edit


def _hide(sheet: int, field: int, *items: int) -> Edit:
    """The items of a table's field hidden: ``items`` alone; ``sheet``, the table's sheet id."""

    def edit(parts: Parts) -> None:
        rels = parts[f"xl/worksheets/_rels/sheet{sheet}.xml.rels"]
        number = re.search(r"pivotTables/pivotTable(\d+)\.xml", rels)
        assert number is not None
        part = f"xl/pivotTables/pivotTable{number[1]}.xml"
        fields = list(
            re.finditer(r"<pivotField\b[^>]*?(?:/>|>.*?</pivotField>)", parts[part], re.S)
        )
        m = fields[field]
        new = re.sub(r'<item (?:h="1" )?x="(\d+)"/>',
                     lambda i: "<item" + (' h="1"' if int(i[1]) in items else "")
                     + f' x="{i[1]}"/>', m[0])  # fmt: skip
        parts[part] = parts[part][: m.start()] + new + parts[part][m.end() :]

    return edit


def _in(folder: str, pattern: str, new: str) -> Edit:
    def edit(parts: Parts) -> None:
        part = next(p for p in sorted(parts) if re.match(rf"xl/{folder}/\w+\.xml$", p))
        _sub(parts, part, pattern, new)

    return edit


_TEXTS: list[Any] = ["co-op", "coop", "co op", "résumé", "resume", "resumes", "_x", "#tag", "Zed",
                     "äx", "ay", "az", "o'x", "ox", "a.b", "a,b", "(a)", "1a", "100%",
                     Err("#VALUE!"), Err("#DIV/0!"), Err("#N/A"), Err("#NUM!"), 2, 10]  # fmt: skip
_MONTHS: list[Any] = ["Mar", "Jan", "Dec", "apr", "Feb", "Jul"]
_DAYS: list[Any] = ["Wednesday", "Ant", "Monday", "Zoo", "Friday", "Sunday", "Moo", 3]


def _keys(before: list[Any], gone: Any, new: Any) -> dict[str, Any]:
    after = [new if v == gone else v for v in before]
    return {"before": [["Key", "One"]] + [[v, 1] for v in before],
            "after": [["Key", "One"]] + [[v, 1] for v in after], "cells": {}}  # fmt: skip


BUILT: dict[str, dict[str, Any]] = {
    "texts": _keys(_TEXTS, "ay", "a-z"),
    "months": _keys(_MONTHS, "Feb", "May"),
    "days": _keys(_DAYS, "Friday", "Tuesday"),
    # the first date and the only fraction leaving: the cache field's bounds and flags
    "dates_gone": _keys(
        [D(2020, 1, 1), D(2021, 5, 5), D(2022, 2, 2), D(2022, 2, 2)], D(2020, 1, 1), D(2021, 6, 6)
    ),
    "numbers_gone": _keys([0.5, 3, 7, 7], 0.5, 4),
    "text_gone": _keys([1, 3, "x", 7], "x", 4),
}
# case: its base and what is edited in it
CASES: dict[str, tuple[str, list[Edit]]] = {
    "only_chosen_gone": ("one", [_choose("Slicer_Region", NORTH),
                                 _hide(PIVOT, 0, EAST, SOUTH, WEST)]),
    "none_chosen": ("all", [_choose("Slicer_Region")]),
    "table_disagrees": ("two_of_four", [_hide(PIVOT, 0)]),
    "slicer_disagrees": ("two_of_four", [_choose("Slicer_Region", EAST, NORTH, SOUTH, WEST)]),
    "sorts": ("off_axis", [_option("Slicer_Region", sortOrder="descending"),
                           _option("Slicer_Code", sortOrder="descending",
                                   crossFilter="showItemsWithNoData"),
                           _option("Slicer_Product", crossFilter="none")]),
    "sorts_down": ("off_axis", [_option("Slicer_Product", sortOrder="descending"),
                                _option("Slicer_Region", crossFilter="showItemsWithNoData")]),
    "missing_not_shown": ("two_of_four", [_option("Slicer_Region", showMissing="0")]),
    "both": ("beside", [_connect("slicerCaches", "Slicer_Region", (PIVOT, "PT"), (COPY, "PT")),
                        _hide(COPY, 0, EAST)]),
    # Region over both tables, Product's other slicer on the copy alone, one slicer on no table
    "both_apart": ("copied", [
        _connect("slicerCaches", "Slicer_Region", (PIVOT, "PT"), (COPY, "PT")),
        _connect("slicerCaches", "Slicer_Region1"),
        _choose("Slicer_Region", EAST, NORTH, SOUTH, WEST), _hide(PIVOT, 0),
        _choose("Slicer_Product1", CHERRY), _hide(COPY, 1, 0, 1, 2, 3)]),
    "hidden_other": ("columns", [_choose("Slicer_Product", 0, 1, 2, 3, 4), _hide(PIVOT, 1),
                                 _hide(PIVOT, 0, SOUTH)]),
    "page_chosen_gone": ("page_chosen_first", [
        _choose("Slicer_Product", BANANA),
        _in("pivotTables", r'<pageField fld="1" item="3"', '<pageField fld="1" item="1"')]),
    "another_cache": ("two_caches", [_connect("slicerCaches", "Slicer_Region", (PIVOT, "PT"),
                                              (PIVOT, "PT2"))]),
    "timeline_both": ("timeline_beside", [_connect("timelineCaches", "NativeTimeline_Date",
                                                   (PIVOT, "PT"), (COPY, "PT"))]),
    "timeline_disagrees": ("timeline", [_in("pivotTables", 'val="45352"', 'val="45658"'),
                                        _in("pivotTables", 'val="45657"', 'val="46022"')]),
    "timeline_not_chosen": ("timeline", [
        _in("timelineCaches", 'filterType="dateBetween"><selection [^>]*/>',
            'filterType="unknown">')]),
}  # fmt: skip
NAMES = [*CASES, *BUILT]


def template(case: str) -> bytes:
    """The case's base with its parts edited."""
    base, edits = CASES[case]
    with zipfile.ZipFile(pivot_slicers.FILES / f"{base}.before.xlsx") as z:
        names = z.namelist()
        raw = {n: z.read(n) for n in names}
    parts = {n: raw[n].decode() for n in names if n.endswith((".xml", ".rels"))}
    for edit in edits:
        edit(parts)
    out = io.BytesIO()
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for n in names:
            z.writestr(n, parts[n].encode() if n in parts else raw[n])
    return out.getvalue()


def before(case: str) -> bytes:
    """The workbook the refresh starts from."""
    if case in CASES:
        return template(case)
    return (FILES / f"{case}.before.xlsx").read_bytes()


def ref(case: str) -> str:
    """The source's range."""
    return pivot_refresh._ref(BUILT[case]["before"]) if case in BUILT else pivot_slicers.REF


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in NAMES:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        if case in BUILT:
            pivot_refresh._book(out[case], BUILT[case])
        else:
            out[case].write_bytes(template(case))
    return out


def _steps() -> dict[str, list[dict[str, object]]]:
    out: dict[str, list[dict[str, object]]] = {}
    for k, case in enumerate(NAMES):
        steps: list[dict[str, object]] = []
        if case in BUILT:
            steps = [
                {"op": "pivot_table", "source": f"Data!{ref(case)}", "destination": "Pivot!A3",
                 "name": "PT", "rows": ["Key"], "values": [{"field": "One", "function": "sum"}]},
                _slicer("Key"),
                *([{"op": "timeline", "pivot": "PT", "field": "Key", "sheet": "Pivot"}]
                  if case == "dates_gone" else []),
                {"op": "save_as", "name": f"case{k:02d}.before.xlsx", "format": "xlsx"},
            ]  # fmt: skip
        out[case] = [
            *steps,
            {"op": "copy_range", "range": f"Next!{ref(case)}", "destination": "Data!A1"},
            {"op": "refresh_pivot", "pivot": "PT"},
        ]
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook whose pivot tables have slicers or timelines (or build one), "
        "copy a changed source over the pivot's source, refresh the pivot table and save an "
        ".xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_slicer_states.tsv``, its job, and the kept builds."""
    FILES.mkdir(parents=True, exist_ok=True)
    for k, case in enumerate(NAMES):
        path = result / "artifacts" / f"case{k:02d}.before.xlsx"
        if path.exists():
            (FILES / f"{case}.before.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    method = [
        "method: the job beside this file opens a copy of each case's base (written or built by",
        "  capture/pivot_slicer_states.py; the built ones kept stripped as",
        "  tests/files/pivot_slicer_states/<case>.before.xlsx), copies the changed source over",
        "  the pivot's source, refreshes the pivot table and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_slicer_states.py", method, job, result, _steps(),
                          pivot_slicers.records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_slicer_states.tsv``."""
    method = (
        "each case's base (written by capture/pivot_slicer_states.py, or kept from the Windows "
        "job) opened, the changed source copied over the pivot's source and the pivot table "
        "refreshed through AppleScript (copy range, refresh table), and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_slicer_states.py", NAMES, before, ref,
                                      method, pivot_slicers.records, '"PT"')  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
