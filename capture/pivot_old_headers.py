"""What Excel writes refreshing pivot tables with times, aligned base styles and header formats.

    uv run python -m capture.pivot_old_headers write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_old_headers read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_old_headers mac                      # <suite>.tsv

Each case's base is the table of ``tests/files/pivot_options/r1.xlsx`` (Region and Product on the
rows, Year on the columns, Sum of Amount) or ``rc.xlsx`` (Count of Amount beside it):

- ``times_*``: Product's source cells (Year's in ``times_columns``) times of day, dates of 1900 and
  dates with a time, each in a format of its kind;
- ``center_*``: the workbook's Normal style centered vertically, as East Asian editions have it;
- ``indent_center``: a format of the table's own setting an indent, then one centering;
- ``head_*``: a format record of the values' or totals' labels, in the classic layout and not,
  without column fields, without row fields, with one data field and with two.

Each case is opened, its pivot table refreshed (on Windows by the job's ``refresh_pivot``, an
operation listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case: the
pivot parts and sheet ``Pivot``'s cells, each cell's format and borders resolved.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

import xlio.edit
from capture import (
    apply_job,
    cli,
    pivot_old_formats,
    pivot_options,
    pivot_tabular,
    pivot_totals,
)
from capture.pivot_old_formats import _RED, _VALUES, _area, _ref, _table, _without

SUITE = "pivot_old_headers"
_TIMES = [(0.6875, 18), (0.25, 21), (1.0, 14), (1.5208333333333333, 22), (59.0, 14), (61.0, 14),
          (45000.0, 14), (45000.25, 22), (0.0, 18)]  # fmt: skip
"""Serial numbers and the built-in format of each cell."""
_LABELS = 'dataOnly="0" labelOnly="1"'
HEADS = {
    "grand": _area(f'{_LABELS} grandCol="1"'),
    "grand_both": _area('dataOnly="0" grandCol="1"'),
    "grand_row": _area(f'{_LABELS} grandRow="1"'),
    "values": _area(_LABELS, _ref(_VALUES)),
    "values_first": _area(_LABELS, _ref(_VALUES, [0])),
    "values_both": _area('dataOnly="0"', _ref(_VALUES)),
    "button_values": _area(f'field="-2" type="button" {_LABELS} axis="axisValues"'),
    "button_columns": _area(f'field="-2" type="button" {_LABELS} axis="axisCol"'),
    "origin": _area(f'type="origin" {_LABELS}'),
    "top_right": _area(f'type="topRight" {_LABELS}'),
}
"""The header records, by name."""
_SHAPES = ("rows", "rows_two", "columns")


def _cases() -> list[str]:
    out = ["times_compact", "times_tabular", "times_columns", "center_compact", "center_tabular",
           "center_no_style", "indent_center", "indent_center_tabular"]  # fmt: skip
    for layout in ("classic", "plain"):
        for shape in _SHAPES:
            out += [f"head_{layout}_{shape}_{name}" for name in HEADS]
    return out


CASES = _cases()


def _timed(data: bytes, column: int) -> bytes:
    """The source's ``column`` holding ``_TIMES`` in turn."""
    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(data)) as package:
        sheet, styles = package.sheet("Data"), package.styles
        for k in range(15):
            value, number = _TIMES[k % len(_TIMES)]
            style = styles.cell_format(0, xlio.edit.Change(number_format=number))
            sheet.set(2 + k, column, value, style=style)
        package.save_to(out)
    return out.getvalue()


def _head(case: str) -> tuple[str, list[str], str]:
    """A ``head_*`` case: its layout, the shape's name, its record."""
    _, layout, rest = case.split("_", 2)
    shape = next(s for s in sorted(_SHAPES, key=len, reverse=True) if rest.startswith(s))
    return layout, [shape], HEADS[rest[len(shape) + 1 :]]


def _base(case: str) -> bytes:
    base = "rc" if "_two_" in case else "r1"
    data = (pivot_options.FILES / f"{base}.xlsx").read_bytes()
    if case in ("times_tabular", "center_tabular", "indent_center_tabular") or (
        case.startswith("head_")
    ):
        data = pivot_tabular.tabular(data)
    if case.startswith("times_"):
        return _timed(data, 3 if case == "times_columns" else 2)
    records: list[tuple[str, str]] = []
    if case.startswith("indent"):
        values = _area("")
        records = [(values, '<dxf><alignment horizontal="center" readingOrder="0"/></dxf>'),
                   (values, '<dxf><alignment horizontal="left" indent="3"/></dxf>')]  # fmt: skip
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                xml = body.decode("utf-8")
                if case.startswith("head_"):
                    layout, (shape,), area = _head(case)
                    records = [(area, _RED)]
                    if layout == "classic":
                        xml = _table(gridDropZones="1")(xml)
                    if shape == "rows_two":  # the values field alone on the columns
                        xml = re.sub(r'(<pivotField\b[^>]*?)\saxis="axisCol"', r"\1", xml)
                        alone = '<colFields count="1"><field x="-2"/></colFields>'
                        xml = re.sub(r"<colFields\b.*?</colFields>", alone, xml)
                        xml = re.sub(r"<colItems\b.*?</colItems>", '<colItems count="2"><i><x/></i>'
                                     '<i i="1"><x v="1"/></i></colItems>', xml)  # fmt: skip
                    else:
                        xml = _without("colFields" if shape == "rows" else "rowFields")(xml)
                if not case.endswith(("compact", "tabular")):
                    xml = re.sub(r'(<pivotTableStyleInfo\b[^>]*?)\sname="[^"]*"', r"\1", xml)
                if records:
                    made = "".join(f'<format dxfId="{k}">{area}</format>'
                                   for k, (area, _) in enumerate(records))  # fmt: skip
                    made = f'<formats count="{len(records)}">{made}</formats>'
                    xml = xml.replace("</dataFields>", f"</dataFields>{made}")
                body = xml.encode("utf-8")
            elif info.filename == "xl/styles.xml":
                if records or case.startswith("head_"):
                    records = records or [(_head(case)[2], _RED)]
                    made = "".join(dxf for _, dxf in records)
                    made = f'<dxfs count="{len(records)}">{made}</dxfs>'
                    body = body.replace(b'<dxfs count="0"/>', made.encode())
                if case.startswith("center"):
                    body = re.sub(rb'(<cell(?:Style)?Xfs\b[^>]*><xf\b[^>]*?)/>',
                                  rb'\1 applyAlignment="1"><alignment vertical="center"/></xf>',
                                  body)  # fmt: skip
            dst.writestr(info, body)
    return out.getvalue()


records = pivot_old_formats.records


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
        f"{SUITE}: open a workbook with a pivot table over times, an aligned Normal style or "
        "formats of its headers, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_old_headers.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_old_headers.py from a table Excel built), refreshes the pivot table",
        "  (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_old_headers.py", method, job, result, _steps(),
                          records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_old_headers.tsv``."""
    method = (
        "each case's base (written by capture/pivot_old_headers.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_old_headers.py", CASES, _base,
                                      lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
