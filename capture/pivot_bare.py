"""What Excel makes of pivot tables with little on them: page fields alone, columns alone, nothing.

    uv run python -m capture.pivot_bare write JOB_ID OUT_DIR         # the Windows job
    uv run python -m capture.pivot_bare read JOB_DIR RESULT_DIR      # windows/<suite>.tsv
    uv run python -m capture.pivot_bare write_written JOB_ID OUT_DIR     # the written tables' job
    uv run python -m capture.pivot_bare read_written JOB_DIR RESULT_DIR  # <suite>_written.tsv
    uv run python -m capture.pivot_bare mac                          # <suite>.tsv, first refreshes

``BUILT``: tables built over the 24 records of ``capture/pivot_field_moves.py`` whose fields and
values then go (``pivot_settings``, and the menu's Remove by keys), but for their page fields,
their column field, or none at all; refreshed, moved, and given a field again. ``WRITTEN``: the
table ``columns`` of capture ``pivot_layouts`` written as a library writes a table it never laid
out: no row or column lines, no items but the subtotal's (Excel may quit opening a field with none
at all: capture ``pivot_load``), no cells, the cache without its records or shared items, to be
refreshed as the file opens (``refreshOnLoad``); with its column field alone, its row field alone,
a page field alone, or no fields, the empty ones at several locations. A copy is kept before the
steps (stripped, as ``tests/files/pivot_bare/<case>.xlsx``) and saved after each, and recorded as
``capture/pivot_field_moves.py`` records its own.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli, pivot_layouts, pivot_refresh, pivot_totals
from capture import pivot_field_moves as moves
from capture.fixtures import strip
from capture.pivot_field_moves import Step, _keys, _settings, _table, _to
from capture.pivot_load import anonymous

SUITE = "pivot_bare"
FILES = Path(__file__).resolve().parent.parent / "tests" / "files" / SUITE
_REFRESH: Step = {"op": "refresh_pivot", "pivot": "PT"}
_R, _C, _Y = "Region", "Channel", "Year"


def _less(cell: str, *fields: str) -> list[Step]:
    """The value field off (its cell's menu), and these fields."""
    return [_keys(cell, *moves._REMOVE), *(_to(f, "hidden") for f in fields)]


_ADD = _to(_R, "rows")
# case: (what builds the table, its steps)
BUILT: dict[str, tuple[list[Step], list[Step]]] = {
    "page": ([_table([_R], [], [_Y]), *_less("B4", _R)], [_REFRESH, _ADD]),
    "pages": ([_table([_R], [], [_Y, _C]), *_less("B5", _R)], [_REFRESH, _ADD]),
    "page_chosen": ([_table([_R], [], [_Y]), _settings({"field": _Y, "current_page": "2024"}),
                     *_less("B4", _R)], [_REFRESH, _ADD]),
    "page_plain": ([_table([_R], [], [_Y]), _settings({"style": ""}), *_less("B4", _R)],
                   [_REFRESH]),
    "page_leaves": ([_table([_R], [], [_Y]), *_less("B4", _R)], [_to(_Y, "hidden"), _REFRESH]),
    "nothing": ([_table([_R], [], []), *_less("B4", _R)],
                [_REFRESH, {"op": "cut_range", "range": "Pivot!A3:C20", "destination": "Pivot!F5"},
                 _REFRESH, _ADD]),
    "columns": ([_table([], [_C], []), *_less("B5")], [_REFRESH, _ADD]),
    "columns_no_grand": ([_table([], [_C], []), _settings({"row_grand": False}), *_less("B5")],
                         [_REFRESH]),
}  # fmt: skip
# case: (the fields left, the location's attributes, the table's other attributes)
WRITTEN: dict[str, tuple[str, str, str]] = {
    "written_columns": ("columns", 'ref="A3:D8" firstHeaderRow="1" firstDataRow="2" '
                        'firstDataCol="1"', ""),
    "written_columns_no_grand": ("columns", 'ref="A3:D8" firstHeaderRow="1" firstDataRow="2" '
                                 'firstDataCol="1"', ' rowGrandTotals="0" colGrandTotals="0"'),
    "written_rows": ("rows", 'ref="A3:D8" firstHeaderRow="1" firstDataRow="1" firstDataCol="1"',
                     ""),
    "written_page": ("page", 'ref="A3:D8" firstHeaderRow="1" firstDataRow="1" firstDataCol="1" '
                     'rowPageCount="1" colPageCount="1"', ""),
    "written_page_cell": ("page", 'ref="A3" firstHeaderRow="0" firstDataRow="0" firstDataCol="0" '
                          'rowPageCount="1" colPageCount="1"', ""),
    "written_nothing": ("none", 'ref="G2:M34" firstHeaderRow="1" firstDataRow="1" '
                        'firstDataCol="1"', ""),
    "written_nothing_cell": ("none", 'ref="E5" firstHeaderRow="0" firstDataRow="0" '
                             'firstDataCol="0"', ""),
    "written_nothing_small": ("none", 'ref="B2:C3" firstHeaderRow="1" firstDataRow="1" '
                              'firstDataCol="0"', ""),
    "written_nothing_wide": ("none", 'ref="A3:H6" firstHeaderRow="1" firstDataRow="2" '
                             'firstDataCol="1"', ""),
}  # fmt: skip
_ITEM = '<items count="1"><item t="default"/></items>'
_AXES = {"columns": (2, "axisCol", "colFields"), "rows": (0, "axisRow", "rowFields")}


def _written_table(case: str, xml: str) -> str:
    """The table's part with the case's one field, no lines and no items."""
    left, location, attributes = WRITTEN[case]
    xml = re.sub(r"<(rowFields|rowItems|colFields|colItems|dataFields)\b.*?</\1>", "", xml)
    fields = ['<pivotField showAll="0"/>'] * 4
    placed = ""
    if left in _AXES:
        k, axis, name = _AXES[left]
        fields[k] = f'<pivotField axis="{axis}" showAll="0">{_ITEM}</pivotField>'
        placed = f'<{name} count="1"><field x="{k}"/></{name}>'
    elif left == "page":
        fields[1] = f'<pivotField axis="axisPage" showAll="0">{_ITEM}</pivotField>'
        placed = '<pageFields count="1"><pageField fld="1" hier="-1"/></pageFields>'
    made = f'<pivotFields count="4">{"".join(fields)}</pivotFields>{placed}'
    xml = re.sub(r"<pivotFields\b.*?</pivotFields>", made, xml)
    xml = re.sub(r"<location\b[^>]*/>", f"<location {location}/>", xml)
    return xml.replace(' name="PT"', f' name="PT"{attributes}', 1)


def _written(case: str) -> bytes:
    """Capture ``pivot_layouts``' table ``columns`` as a library writes one it never laid out."""
    out = io.BytesIO()
    source = pivot_layouts.FILES / "columns.built.xlsx"
    with zipfile.ZipFile(source) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for info in src.infolist():
            name, body = info.filename, src.read(info)
            if name.startswith("xl/pivotCache/") and (
                "Records" in name or name.endswith("pivotCacheDefinition1.xml.rels")
            ):
                continue
            text = body.decode("utf-8") if name.endswith(".xml") else ""
            if name == "[Content_Types].xml":
                text = re.sub(r'<Override PartName="/xl/pivotCache/pivotCacheRecords1.xml"[^>]*/>',
                              "", text)  # fmt: skip
            elif name == "xl/pivotCache/pivotCacheDefinition1.xml":
                text = re.sub(r"<sharedItems\b[^>]*?(?:/>|>.*?</sharedItems>)", "<sharedItems/>",
                              text)  # fmt: skip
                text = re.sub(r' (?:recordCount|refreshedBy|refreshedDate)="[^"]*"', "", text)
                text = text.replace(' r:id="rId1"', ' saveData="1" refreshOnLoad="1"', 1)
            elif name == "xl/pivotTables/pivotTable1.xml":
                text = _written_table(case, text)
            elif name == "xl/worksheets/sheet3.xml":
                text = re.sub(r"<sheetData>.*</sheetData>", "<sheetData/>", text, flags=re.S)
                text = re.sub(r"<dimension\b[^>]*/>", "", text)
            dst.writestr(name, text.encode("utf-8") if text else body)
    return out.getvalue()


_OF_BUILT = {case: steps for case, (_, steps) in BUILT.items()}
_OF_WRITTEN = {case: [_REFRESH] for case in WRITTEN}
CASES: dict[str, list[Step]] = {**_OF_BUILT, **_OF_WRITTEN}


def _copy(k: int, n: int) -> str:
    """The name of a case's copy after its step ``n``, 0 for the table before them."""
    return f"case{k:02d}.{n}.xlsx"


def _steps(cases: dict[str, list[Step]]) -> dict[str, list[Step]]:
    out: dict[str, list[Step]] = {}
    for k, (case, steps) in enumerate(cases.items()):
        every: list[Step] = [*BUILT.get(case, ([], []))[0],
                             {"op": "save_as", "name": _copy(k, 0), "format": "xlsx"}]  # fmt: skip
        for n, step in enumerate(steps, 1):
            every += [step, {"op": "save_as", "name": _copy(k, n), "format": "xlsx"}]
        out[case] = every
    return out


def bases(folder: Path, cases: dict[str, list[Step]]) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in cases:
        out[case] = folder / f"{SUITE}_{case}.xlsx"
        if case in WRITTEN:
            out[case].write_bytes(_written(case))
        else:
            pivot_refresh._book(out[case], moves._DATA)
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The folder of the Windows job for the tables Excel builds."""
    purpose = (
        f"{SUITE}: build a pivot table and leave it with page fields alone, a column field alone "
        "or no fields, refresh it, move it and give it a field, saving a copy after each"
    )
    made = bases(out / f"{job_id}.bases", _OF_BUILT)
    return apply_job.write(job_id, out, purpose, _steps(_OF_BUILT), made)


def write_written(job_id: str, out: Path) -> Path:
    """The folder of the Windows job for the tables written as a library writes them."""
    purpose = (
        f"{SUITE}_written: open a workbook whose pivot table a library wrote without laying it "
        "out, with one field or none, save a copy, refresh the table and save another"
    )
    made = bases(out / f"{job_id}.bases", _OF_WRITTEN)
    return apply_job.write(job_id, out, purpose, _steps(_OF_WRITTEN), made)


def _read(suite: str, cases: dict[str, list[Step]], job: Path, result: Path) -> Path:
    numbers = {case: k for k, case in enumerate(cases)}
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_bare.py), builds the table and takes its fields off where the case does,",
        "  saves a copy (0; kept stripped as tests/files/pivot_bare/<case>.xlsx where Excel built",
        "  it), takes the case's steps and saves a copy after each, recorded with the number of",
        "  the step before the kind",
    ]

    def every(case: str, _: bytes) -> list[list[str]]:
        out = []
        for n in range(len(cases[case]) + 1):
            copy = (result / "artifacts" / _copy(numbers[case], n)).read_bytes()
            out += [[f"{n}:{row[0]}", *row[1:]] for row in moves.records(copy)]
        return out

    return apply_job.read(suite, "capture/pivot_bare.py", method, job, result, _steps(cases),
                          moves.records, case_records=every)  # fmt: skip


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_bare.tsv``, its job, and the kept tables."""
    FILES.mkdir(parents=True, exist_ok=True)
    for k, case in enumerate(BUILT):
        path = result / "artifacts" / _copy(k, 0)
        if path.exists():
            (FILES / f"{case}.xlsx").write_bytes(strip(anonymous(path.read_bytes())))
    return _read(SUITE, _OF_BUILT, job, result)


def read_written(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_bare_written.tsv`` and its job."""
    return _read(f"{SUITE}_written", _OF_WRITTEN, job, result)


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_bare.tsv``, each case's first refresh."""
    method = (
        "each case's table (tests/files/pivot_bare/<case>.xlsx, or written by "
        "capture/pivot_bare.py) opened, refreshed through AppleScript (refresh table), and an "
        ".xlsx copy saved"
    )
    cases = [c for c, steps in CASES.items() if steps[0] == _REFRESH]

    def base(case: str) -> bytes:
        return _written(case) if case in WRITTEN else (FILES / f"{case}.xlsx").read_bytes()

    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_bare.py", cases, base, lambda _: None,
                                      method, moves.records, '"PT"')  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "write_written": (write_written, ["job_id", "out:path"], "write the written tables' job"),
        "read_written": (read_written, ["job:path", "result:path"], "read that job's result"),
        "mac": (mac, [], "run the first refreshes in Excel for Mac"),
    })  # fmt: skip
