"""What Excel writes changing the settings, values, items and source of a pivot table that exists.

    uv run python -m capture.pivot_changes write JOB_ID OUT_DIR       # Windows: the settings
    uv run python -m capture.pivot_changes read JOB_DIR RESULT_DIR    # windows/<suite>.tsv
    uv run python -m capture.pivot_changes mac                        # the items and the source
    uv run python -m capture.pivot_changes mac_refresh FOLDER         # Windows' copies refreshed
    uv run python -m capture.pivot_changes write_refresh JOB_ID OUT_DIR FOLDER  # the Mac's
    uv run python -m capture.pivot_changes read_refresh JOB_DIR RESULT_DIR

Each case's base is a table Excel for Windows built (``BASES``: two data fields; one data field with
formats of the table's own; a page field; a label filter beside a slicer; a slicer of its own field;
two tables on one cache), one amount of its source set to 1000 after the build, so that a change
computed from the stored records is told from one that reads the source. ``SETTINGS`` are changed by
the job's ``pivot_settings`` in Excel for Windows; ``ITEMS`` by AppleScript in Excel for Mac: items
hidden, shown, renamed, collapsed and moved, data fields removed and moved, and the source changed
to a longer range, another one, one with other headers, a table and a name. No refresh is asked for.
The copy saved is recorded (``<suite>.tsv`` of each platform); then the other platform opens it,
refreshes the table and saves again (``<suite>_refreshed.tsv``). Recorded per case: the pivot,
slicer and timeline parts and the ``Pivot`` sheets' cells, as ``capture/pivot_slicers.py`` does.
"""

from __future__ import annotations

import io
import json
import re
import zipfile
from pathlib import Path

import xlio.edit
from capture import apply_job, cli, pivot_formats, pivot_slicers, pivot_totals
from capture.probe import CAPTURES

SUITE = "pivot_changes"
COPIES = CAPTURES.parent.parent / "captures_copies"  # not committed: the other platform's bases
FILES = Path(__file__).resolve().parent.parent / "tests" / "files"
BASES = {
    "rc": "pivot_options/rc",  # rows Region, Product; columns Year; Sum and Count of Amount
    "r1": "pivot_options/r1",  # the same, Sum of Amount alone
    "fmt": "pivot_options/r1",  # with formats
    "page": "pivot_pages/page_col.before",  # rows Region, columns Channel, page Product
    "label": "pivot_slicer_filters/label.before",  # rows Region; a slicer of Product
    "slicer": "pivot_slicers/one.before",  # rows Region, its slicer
    "shared": "pivot_slicers/beside.before",  # rows Region on two sheets, one cache, one slicer
}
_AMOUNT = {"page": (2, 4), "label": (2, 5), "slicer": (2, 5), "shared": (2, 5)}  # else D2
Setting = dict[str, object]


def _t(**settings: object) -> Setting:
    return dict(settings)


def _f(field: str, **settings: object) -> Setting:
    return {"field": field, **settings}


def _d(data_field: str, **settings: object) -> Setting:
    return {"data_field": data_field, **settings}


def _a(field: str, **settings: object) -> Setting:
    return {"add_data_field": field, **settings}


_SUM = "Sum of Amount"
SETTINGS: dict[str, tuple[str, list[Setting]]] = {
    # the table's
    "tabular": ("rc", [_t(row_axis_layout="tabular")]),
    "outline": ("rc", [_t(row_axis_layout="outline")]),
    "row_grand": ("rc", [_t(row_grand=False)]),
    "column_grand": ("rc", [_t(column_grand=False)]),
    "no_grand": ("rc", [_t(row_grand=False, column_grand=False)]),
    "null_string": ("rc", [_t(null_string="-")]),
    "null_off": ("rc", [_t(display_null_string=False)]),
    "error_string": ("rc", [_t(display_error_string=True, error_string="err")]),
    "merge": ("rc", [_t(row_axis_layout="tabular"), _t(merge_labels=True)]),
    "style": ("rc", [_t(style="PivotStyleMedium9")]),
    "style_none": ("rc", [_t(style="")]),
    "values_rows": ("rc", [_t(values_orientation="rows")]),
    "values_first": ("rc", [_t(values_position=1)]),
    # a field's
    "no_subtotals": ("rc", [_f("Region", subtotals=[])]),
    "subtotals_two": ("rc", [_f("Region", subtotals=["sum", "average"])]),
    "subtotals_inner": ("rc", [_f("Product", subtotals=["max"])]),
    "subtotals_bottom": ("rc", [_f("Region", subtotal_location="bottom")]),
    "subtotals_back": ("rc", [_f("Region", subtotals=["sum"]),
                              _f("Region", subtotals=["automatic"])]),
    "field_tabular": ("rc", [_f("Region", layout_form="tabular")]),
    "field_outline": ("rc", [_f("Region", compact_row=False)]),
    "repeat": ("rc", [_t(row_axis_layout="tabular"), _f("Region", repeat_labels=True)]),
    "blank_line": ("rc", [_f("Region", blank_line=True)]),
    "show_all": ("rc", [_f("Product", show_all_items=True)]),
    "caption": ("rc", [_f("Region", caption="Area")]),
    "descending": ("rc", [_f("Region", auto_sort={"order": "descending"})]),
    "ascending": ("rc", [_f("Product", auto_sort={"order": "ascending"})]),
    "by_value": ("rc", [_f("Product", auto_sort={"order": "descending", "by": _SUM})]),
    "columns_descending": ("rc", [_f("Year", auto_sort={"order": "descending"})]),
    # the values'
    "add": ("r1", [_a("Amount", function="max")]),
    "add_to_two": ("rc", [_a("Amount", function="average")]),
    "add_other": ("r1", [_a("Year", function="count", caption="Years")]),
    "add_region": ("r1", [_a("Region", function="count")]),  # a field on the rows
    "function": ("r1", [_d(_SUM, function="max")]),
    "function_caption": ("r1", [_d(_SUM, function="count", caption="How many")]),
    "name": ("r1", [_d(_SUM, caption="Total")]),
    "format": ("r1", [_d(_SUM, number_format="0.00")]),
    "format_custom": ("r1", [_d(_SUM, number_format='#,##0.0" u"')]),
    "of_total": ("r1", [_d(_SUM, calculation="percent_of_total")]),
    "of_column": ("rc", [_d(_SUM, calculation="percent_of_column")]),
    "running": ("r1", [_d(_SUM, calculation="running_total", base_field="Product")]),
    "difference": ("r1", [_d(_SUM, calculation="difference_from", base_field="Year",
                             base_item="(previous)")]),
    "of_east": ("r1", [_d(_SUM, calculation="percent_of", base_field="Region",
                          base_item="East")]),
    "rank": ("r1", [_d(_SUM, calculation="rank_descending", base_field="Product")]),
    "of_parent": ("r1", [_d(_SUM, calculation="percent_of_parent_row")]),
    "shown_back": ("r1", [_d(_SUM, calculation="percent_of_total"), _d(_SUM, calculation="none")]),
    # the page's
    "page_item": ("page", [_f("Product", current_page="Apple")]),
    "page_back": ("page", [_f("Product", current_page="Apple"),
                           _f("Product", current_page="(All)")]),
    "page_several": ("page", [_f("Product", multiple_page_items=True)]),
    # beside formats, a filter, slicers, another table
    "fmt_tabular": ("fmt", [_t(row_axis_layout="tabular")]),
    "fmt_outline": ("fmt", [_t(row_axis_layout="outline")]),
    "fmt_no_grand": ("fmt", [_t(row_grand=False, column_grand=False)]),
    "fmt_no_subtotals": ("fmt", [_f("Region", subtotals=[])]),
    "fmt_subtotals": ("fmt", [_f("Region", subtotals=["sum", "average"])]),
    "fmt_descending": ("fmt", [_f("Region", auto_sort={"order": "descending"})]),
    "fmt_add": ("fmt", [_a("Amount", function="max")]),
    "fmt_add_rows": ("fmt", [_a("Amount", function="max"), _t(values_orientation="rows")]),
    "fmt_function": ("fmt", [_d(_SUM, function="max")]),
    "fmt_blank_line": ("fmt", [_f("Region", blank_line=True)]),
    "fmt_format": ("fmt", [_d(_SUM, number_format="0.00")]),
    "label_tabular": ("label", [_t(row_axis_layout="tabular")]),
    "label_descending": ("label", [_f("Region", auto_sort={"order": "descending"})]),
    "label_add": ("label", [_a("Amount", function="max")]),
    "label_caption": ("label", [_f("Region", caption="Area")]),
    "slicer_tabular": ("slicer", [_t(row_axis_layout="tabular")]),
    "slicer_descending": ("slicer", [_f("Region", auto_sort={"order": "descending"})]),
    "slicer_add": ("slicer", [_a("Amount", function="max")]),
    "slicer_caption": ("slicer", [_f("Region", caption="Area")]),
    "shared_tabular": ("shared", [_t(row_axis_layout="tabular")]),
    "shared_add": ("shared", [_a("Amount", function="max")]),
    "shared_add_code": ("shared", [_a("Code", function="max")]),
    "shared_caption": ("shared", [_f("Region", caption="Area")]),
}  # fmt: skip


def _item(field: str, item: str, change: str) -> str:
    prop, value = change.split("=")
    return f'set {prop} of pivot item "{item}" of pivot field "{field}" of pt to {value}'


def _hide(field: str, item: str) -> str:
    return _item(field, item, "visible=false")


def _source(text: str) -> str:
    return f'set (source data of pt) to "{text}"'  # "set source data" is a chart's command


_REMOVE = 'set pivot field orientation of data field "{}" of pt to orient as hidden'
ITEMS: dict[str, tuple[str, list[str]]] = {
    "hide": ("rc", [_hide("Region", "North")]),
    "hide_inner": ("rc", [_hide("Product", "B")]),
    "hide_column": ("rc", [_hide("Year", "2023")]),
    "hide_two": ("rc", [_hide("Product", "B"), _hide("Product", "C")]),
    "hide_show": ("rc", [_hide("Region", "North"), _item("Region", "North", "visible=true")]),
    "rename": ("rc", [_item("Region", "East", 'caption="E1"')]),
    "rename_back": ("rc", [_item("Region", "East", 'caption="E1"'),
                           _item("Region", "E1", 'caption="East"')]),
    "collapse": ("rc", [_item("Region", "East", "show detail=false")]),
    "collapse_expand": ("rc", [_item("Region", "East", "show detail=false"),
                               _item("Region", "East", "show detail=true")]),
    "collapse_field": ("rc", ['set show detail of pivot field "Region" of pt to false']),
    "move_first": ("rc", [_item("Region", "North", "position=1")]),
    "move_last": ("rc", [_item("Product", "A", "position=4")]),
    "move_column": ("rc", [_item("Year", "2024", "position=1")]),
    "page_hide": ("page", [_hide("Product", "Apple")]),
    "remove_value": ("rc", [_REMOVE.format("Count of Amount2")]),
    "remove_first_value": ("rc", [_REMOVE.format("Sum of Amount")]),
    "remove_only_value": ("r1", [_REMOVE.format("Sum of Amount")]),
    "move_value": ("rc", ['set position of data field "Count of Amount2" of pt to 1']),
    "fmt_hide": ("fmt", [_hide("Region", "North")]),
    "fmt_rename": ("fmt", [_item("Region", "East", 'caption="E1"')]),
    "fmt_collapse": ("fmt", [_item("Region", "East", "show detail=false")]),
    "fmt_move": ("fmt", [_item("Region", "North", "position=1")]),
    "label_rename": ("label", [_item("Region", "West", 'caption="W1"')]),
    "label_hide": ("label", [_hide("Region", "West")]),
    "slicer_hide": ("slicer", [_hide("Region", "East")]),
    "slicer_rename": ("slicer", [_item("Region", "West", 'caption="W1"')]),
    "shared_rename": ("shared", [_item("Region", "West", 'caption="W1"')]),
    "shared_hide": ("shared", [_hide("Region", "West")]),
    "source_longer": ("rc", [_source("Data!R1C1:R18C4")]),
    "source_shorter": ("rc", [_source("Data!R1C1:R10C4")]),
    "source_other": ("rc", [_source("Data!R1C7:R6C10")]),
    "source_headers": ("rc", [_source("Data!R1C12:R6C15")]),
    "source_table": ("rc", [_source("Sales")]),
    "source_name": ("rc", [_source("Span")]),
    "fmt_source": ("fmt", [_source("Data!R1C1:R18C4")]),
    "label_source": ("label", [_source("Data!R1C1:R14C5")]),
    "slicer_source": ("slicer", [_source("Data!R1C1:R14C5")]),
    "shared_source": ("shared", [_source("Data!R1C1:R14C5")]),
}  # fmt: skip
CASES = {**SETTINGS, **ITEMS}


def _formats(data: bytes) -> bytes:
    """``r1`` with formats on a region's label, a product's values, the subtotals, the total."""
    label = 'dataOnly="0" labelOnly="1" fieldPosition="0"'
    looks = ("red", "yellow", "bold", "blue")
    areas: list[pivot_formats.Area] = [
        (label, [(0, [0], "")]),
        ('outline="0" fieldPosition="0"', [(0, [1], 'selected="0"'), (1, [0], "")]),
        ('outline="0" fieldPosition="0"', [(0, None, 'defaultSubtotal="1"')]),
        ('grandRow="1" outline="0" fieldPosition="0"', []),
    ]
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                made = "".join(f'<format dxfId="{k}">{pivot_formats.area(a)}</format>'
                               for k, a in enumerate(areas))  # fmt: skip
                body = body.replace(
                    b"</dataFields>",
                    f'</dataFields><formats count="{len(areas)}">{made}</formats>'.encode(),
                )
            elif info.filename == "xl/styles.xml":
                dxfs = "".join(map(pivot_formats.dxf, looks))
                made = f'<dxfs count="{len(looks)}">{dxfs}</dxfs>'
                body = body.replace(b'<dxfs count="0"/>', made.encode())
            dst.writestr(info, body)
    return out.getvalue()


def _base(case: str) -> bytes:
    name = CASES[case][0]
    data = (FILES / f"{BASES[name]}.xlsx").read_bytes()
    if name == "fmt":
        data = _formats(data)
    source = "source" in case
    with xlio.edit.open(io.BytesIO(data)) as package:
        sheet = package.sheet("Data")
        sheet.set(*_AMOUNT.get(name, (2, 4)), 1000.0)
        if source:
            more = [["West", "B", 2025.0, 7.0], ["Center", "E", 2024.0, 8.0]]
            if name not in ("rc", "fmt"):
                more = [["West", "fig", 4.0, 45400.0, 7.0], ["Center", "pear", 5.0, 45500.0, 8.0]]
            last = 17 if name in ("rc", "fmt") else 13
            for r, record in enumerate(more, last):
                for c, value in enumerate(record, 1):
                    sheet.set(r, c, value)
        if case.startswith("source_"):
            rows = [["Region", "Product", "Year", "Amount"], ["East", "B", 2023.0, 1.0],
                    ["East", "D", 2025.0, 2.0], ["Center", "A", 2024.0, 4.0],
                    ["West", "A", 2023.0, 8.0], ["Center", "B", 2025.0, 16.0]]  # fmt: skip
            for r, record in enumerate(rows, 1):
                for c, value in enumerate(record):
                    sheet.set(r, 7 + c, value)
                    sheet.set(r, 12 + c, "Item" if value == "Product" else value)
            package.book.set_name("Span", "Data!$A$1:$D$18")
        if case == "source_table":
            names = ["Region", "Product", "Year", "Amount"]
            columns = [xlio.edit.TableColumn(k, n) for k, n in enumerate(names, 1)]
            sheet.add_table(1, 1, 18, 4, name="Sales", columns=columns)
        out = io.BytesIO()
        package.save_to(out)
    return _marked(out.getvalue())


def _marked(data: bytes) -> bytes:
    """The workbook with its cache marked as matching its source, as Excel opened it.

    A save of cells changed in the source takes the mark off.
    """
    from xlio._pivot_write import with_clean_mark

    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as old, zipfile.ZipFile(out, "w") as new:
        for info in old.infolist():
            part = old.read(info)
            if info.filename == "xl/pivotCache/pivotCacheDefinition1.xml":
                part = with_clean_mark(part, True)
            new.writestr(info, part)
    return out.getvalue()


def records(data: bytes) -> list[list[str]]:
    return pivot_slicers.records(data)


def bases(folder: Path, cases: list[str]) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in cases:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        out[case].write_bytes(_base(case))
    return out


def _settings() -> dict[str, list[dict[str, object]]]:
    return {case: [{"op": "pivot_settings", "pivot": "PT", "settings": settings}]
            for case, (_, settings) in SETTINGS.items()}  # fmt: skip


def _refresh() -> dict[str, list[dict[str, object]]]:
    return {case: [{"op": "refresh_pivot", "pivot": "PT"}] for case in ITEMS}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder: the settings changed."""
    purpose = (
        f"{SUITE}: open a workbook with a pivot table, change the table's, a field's or a value's "
        "settings and save an .xlsx copy"
    )
    made = bases(out / f"{job_id}.bases", list(SETTINGS))
    return apply_job.write(job_id, out, purpose, _settings(), made)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_changes.tsv`` and its job; the copies are kept beside."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_changes.py from a table Excel built), changes settings of the pivot",
        "  table (pivot_settings) and saves an .xlsx copy, without a refresh",
    ]
    return apply_job.read(SUITE, "capture/pivot_changes.py", method, job, result,
                          _settings(), records)  # fmt: skip


def write_refresh(job_id: str, out: Path, folder: Path) -> Path:
    """The Windows job's folder: the Mac's copies (``<case>.xlsx`` in ``folder``) refreshed."""
    purpose = (
        f"{SUITE}: refresh the pivot table of a workbook Excel for Mac changed and save a copy"
    )
    made = {case: folder / f"{case}.xlsx" for case in ITEMS}
    steps = {case: s for case, s in _refresh().items() if made[case].exists()}
    return apply_job.write(job_id, out, purpose, steps, made)


def read_refresh(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_changes_refreshed.tsv`` and its job."""
    method = [
        "method: the job beside this file opens each copy Excel for Mac saved",
        "  (tests/captures/pivot_changes.tsv), refreshes the pivot table (refresh_pivot) and",
        "  saves an .xlsx copy",
    ]
    manifest = json.loads((job / "job.json").read_text(encoding="utf-8"))
    cases = [c for c in ITEMS if c not in _refused()]
    if len(cases) != len(manifest["workbooks"]):
        raise SystemExit("the job does not hold the cases the Mac changed")
    steps = {case: _refresh()[case] for case in cases}
    return apply_job.read(f"{SUITE}_refreshed", "capture/pivot_changes.py", method, job, result,
                          steps, records)  # fmt: skip


def _refused() -> set[str]:
    """The items' cases Excel for Mac refused, as its capture records them."""
    text = (CAPTURES / f"{SUITE}.tsv").read_text(encoding="utf-8")
    return {line.split("\t")[0] for line in text.splitlines()
            if "\trefused\t" in line and not line.startswith("#")}  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_changes.tsv``, the copies kept in the container."""
    method = (
        "each case's base (written by capture/pivot_changes.py from a table Excel for Windows "
        "built) opened, an item, a data field or the source of the pivot table changed through "
        "AppleScript, without a refresh, and an .xlsx copy saved"
    )
    kept = COPIES
    kept.mkdir(parents=True, exist_ok=True)

    def body(case: str) -> str:
        return ('set pt to pivot table "PT" of worksheet "Pivot" of wb\n'
                + "\n".join(ITEMS[case][1]) + "\n")  # fmt: skip

    done: list[str] = []

    def keep(data: bytes) -> list[list[str]]:
        (kept / f"{len(done)}.xlsx").write_bytes(data)
        done.append("")
        return records(data)

    path = pivot_totals.mac_refreshes(
        SUITE, "capture/pivot_changes.py", list(ITEMS), _base, lambda _: None, method, keep,
        body=body,
    )  # fmt: skip
    taken = [c for c in ITEMS if c not in _refused()]
    for k, case in enumerate(taken):  # the copies by their cases' names
        (kept / f"{k}.xlsx").rename(kept / f"{case}.xlsx")
    return path


def mac_refresh(folder: Path) -> Path:
    """``tests/captures/pivot_changes_refreshed.tsv``: Windows' copies in ``folder`` refreshed."""
    method = (
        "each copy Excel for Windows saved (tests/captures/windows/pivot_changes.tsv) opened, the "
        "pivot table refreshed through AppleScript (refresh table), and an .xlsx copy saved"
    )
    cases = [case for case in SETTINGS if (folder / f"{case}.xlsx").exists()]
    return pivot_totals.mac_refreshes(
        f"{SUITE}_refreshed", "capture/pivot_changes.py", cases,
        lambda case: (folder / f"{case}.xlsx").read_bytes(), lambda _: None, method, records,
        table='"PT"',
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the settings' Windows job"),
        "read": (windows_read, ["job:path", "result:path"], "read its result"),
        "mac": (mac, [], "change the items and the source in Excel for Mac"),
        "mac_refresh": (mac_refresh, ["folder:path"], "refresh Windows' copies in Excel for Mac"),
        "write_refresh": (write_refresh, ["job_id", "out:path", "folder:path"],
                          "write the job that refreshes the Mac's copies"),
        "read_refresh": (read_refresh, ["job:path", "result:path"], "read its result"),
    })  # fmt: skip
