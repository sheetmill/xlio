"""What Excel writes refreshing pivot tables with the values field on the rows beside repeated
labels, blank lines, collapsed items and subtotals by function, and with their page fields laid
across columns.

    uv run python -m capture.pivot_more_layouts write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_more_layouts read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_more_layouts mac                      # <suite>.tsv

The bases are the tables of ``tests/files/pivot_options/`` (``rc``, Region and Product on the
rows, Year on the columns, Sum and Count of Amount; ``r1``, Sum of Amount alone), changed as
``capture/pivot_formats_rows.py`` writes a form and the values field's place, and: ``repeat_*``,
Region's labels repeated (``fillDownLabels``) or every field's by default
(``fillDownLabelsDefault``); ``blank_*``, a blank line after each item of a field
(``insertBlankRow``); ``folded_*``, Region's first item collapsed (``sd="0"``), Year on the page
axis; ``function_*``, Region's subtotals by one function or two; ``pages_*``, two or three fields
on the page axis, ``pageWrap`` and ``pageOverThenDown`` ("Report filter fields per column", "Over,
then down") on a table moved to ``A30``. Each case is opened, its pivot table refreshed (on
Windows by the job's ``refresh_pivot``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case: the
pivot parts and sheet ``Pivot``'s cells, as ``capture/pivot_refresh.py`` records them, each cell's
format resolved (``capture.pivot_formats``).
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path
from typing import Any

from capture import (
    apply_job,
    cli,
    pivot_formats,
    pivot_layout_options,
    pivot_options,
    pivot_refresh,
    pivot_totals,
)
from capture.pivot_formats_rows import FORMS, PLACES
from capture.pivot_values_rows import _to_page

SUITE = "pivot_more_layouts"
_ON_ROWS = [(form, place) for form in ("menu", "compact", "outline", "tabular") for place in PLACES]
# case: the base, the form, the values field's position on the rows, and the change made
CASES: dict[str, dict[str, Any]] = {
    **{f"repeat_{form}_{place}": {"form": form, "at": PLACES[place], "field": (0, "fill")}
       for form in ("outline", "outline_beside", "tabular") for place in PLACES},
    **{f"repeat_all_{form}_{place}": {"form": form, "at": PLACES[place],
                                      "field": (None, "fill_default")}
       for form in ("outline", "tabular") for place in PLACES},
    "repeat_product_tabular_last": {"form": "tabular", "at": 2, "field": (1, "fill")},
    "repeat_menu_first": {"form": "menu", "at": 0, "field": (0, "fill")},
    **{f"blank_{form}_{place}": {"form": form, "at": PLACES[place], "field": (0, "blank")}
       for form, place in _ON_ROWS},
    **{f"blank_product_{form}_{place}": {"form": form, "at": PLACES[place], "field": (1, "blank")}
       for form in ("menu", "tabular") for place in PLACES},
    **{f"folded_{form}_{place}": {"form": form, "at": PLACES[place], "page": True, "folded": True}
       for form, place in _ON_ROWS},
    **{f"function_{form}_{place}_{n}": {"form": form, "at": PLACES[place],
                                        "functions": ["sum", "count"][:n]}
       for form in ("menu", "outline", "tabular") for place in PLACES for n in (1, 2)},
    **{f"pages_three_{'over' if over else 'down'}_{wrap}": {"pages": 3, "over": over, "wrap": wrap}
       for over in (False, True) for wrap in range(4)},
    **{f"pages_two_{'over' if over else 'down'}_1": {"pages": 2, "over": over, "wrap": 1}
       for over in (False, True)},
}  # fmt: skip


def _paged(xml: str, pages: int, over: bool, wrap: int) -> str:
    """Year, then the row fields, on the page axis, its order set, the table at ``A30``."""
    xml = _to_page(xml, 2)
    fields = [2, 0, 1][:pages]
    xml = xml.replace('axis="axisRow"', 'axis="axisPage"', pages - 1)
    left = [f for f in (0, 1) if f not in fields]
    rows = "".join(f'<field x="{f}"/>' for f in left)
    rows = f'<rowFields count="{len(left)}">{rows}</rowFields>' if left else ""
    xml = re.sub(r"<rowFields\b.*?</rowFields>", rows, xml, count=1, flags=re.S)
    body = "".join(f'<pageField fld="{f}" hier="-1"/>' for f in fields)
    xml = re.sub(r"<pageFields\b.*?</pageFields>",
                 f'<pageFields count="{pages}">{body}</pageFields>', xml, flags=re.S)  # fmt: skip
    order = (f' pageWrap="{wrap}"' if wrap else "") + (' pageOverThenDown="1"' if over else "")
    xml = xml.replace(' name="PT"', f'{order} name="PT"', 1)
    line = wrap or pages
    other = -(-pages // line)
    down, across = (other, min(line, pages)) if over and wrap else (min(line, pages), other)
    if over and not wrap:
        down, across = 1, pages
    return re.sub(r"<location\b[^>]*/>", '<location ref="A30:B35" firstHeaderRow="1" '
                  f'firstDataRow="1" firstDataCol="1" rowPageCount="{down}" '
                  f'colPageCount="{across}"/>', xml, count=1)  # fmt: skip


def _changed(xml: str, case: dict[str, Any]) -> str:
    if "pages" in case:
        return _paged(xml, case["pages"], case["over"], case["wrap"])
    table, field = FORMS[case["form"]]
    changes: list[tuple[Any, ...]] = [("values_at", "rows", case["at"])]
    if "functions" in case:
        changes.append(("subtotals", "Region", case["functions"]))
    xml = pivot_options.patch(xml, changes)
    if case.get("page"):
        xml = _to_page(xml, 2)
    if case.get("folded"):  # Region's first item
        xml, n = re.subn(r'<item x="0"/>', '<item x="0" sd="0"/>', xml, count=1)
        assert n == 1
    if "field" in case:
        xml = pivot_layout_options._patch(xml, "", *case["field"])
    xml = re.sub(r'(\sindent="\d+")', rf"\1{table}", xml, count=1)
    return re.sub(r"<pivotField\b((?:\s+(?:axis|dataField)=\"[^\"]*\")*)",
                  rf"<pivotField\1{field}", xml)  # fmt: skip


def _base(name: str) -> bytes:
    case = CASES[name]
    path = pivot_options.FILES / ("r1.xlsx" if "pages" in case else "rc.xlsx")
    out = io.BytesIO()
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                body = _changed(body.decode("utf-8"), case).encode("utf-8")
            dst.writestr(info, body)
    return out.getvalue()


def records(data: bytes) -> list[list[str]]:
    parts = [r for r in pivot_refresh.records(data) if r[0] != "cell"]
    return parts + pivot_formats.records(data)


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
        f"{SUITE}: open a workbook whose pivot table has its values field "
        "on the rows beside layout options, or its page fields across columns, "
        "refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_more_layouts.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_more_layouts.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_more_layouts.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_more_layouts.tsv``."""
    method = (
        "each case's base (written by capture/pivot_more_layouts.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_more_layouts.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
