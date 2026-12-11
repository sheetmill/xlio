"""What Excel writes refreshing pivot tables with options of the PivotTable Options dialog set.

    uv run python -m capture.pivot_table_options write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_table_options read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.pivot_table_options mac                      # <suite>.tsv

Each case's base is a table of capture ``pivot_options`` (``tests/files/pivot_options/``: ``r1``,
Region and Product on the rows, Year on the columns, Sum of Amount; ``rc``, the same with Count of
Amount; ``c1``, Product on the rows, Region and Year on the columns), its row fields in the form the
case gives (``capture/pivot_mixed_forms.py``), with an option set in the file as the dialog writes
it. "Display field captions and filter drop downs" off (``showHeaders="0"``): beside every placement
of the fields and the values field, in each form. "Set print titles" (``fieldPrintTitles``) and
"Repeat row labels on each printed page" (``itemPrintTitles``); "Insert page break after each item"
(Field Settings, ``insertPageBreak``); "Preserve cell formatting on update" off
(``preserveFormatting="0"``), over the table's own formats and formats of its cells alone; "Save
source data with file" off (``saveData="0"``); and the options nothing on the sheet shows,
together (``flags``). Each
case is opened, its pivot table refreshed (on Windows by the job's ``refresh_pivot``, an operation
listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md,
on the Mac through AppleScript, refresh table) and an ``.xlsx`` copy saved. Recorded per case as
``capture/pivot_layout_options.py`` records it (the pivot parts, sheet ``Pivot``'s cells with their
formats, and its merged ranges), and the sheet's page breaks and the workbook's defined names.
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import (
    apply_job,
    cli,
    pivot_collapsed_columns,
    pivot_formats,
    pivot_forms_more,
    pivot_layout_options,
    pivot_mixed_forms,
    pivot_totals,
)
from capture.pivot_collapsed_columns import _DAT, _LAB
from capture.pivot_formats import Area

SUITE = "pivot_table_options"
_HEAD = 'showHeaders="0"'
_FLAGS = ('showDrill="0" printDrill="1" showDataTips="0" enableDrill="0" '
          'fieldListSortAscending="1" customListSort="0"')  # fmt: skip
_FORMATS: list[tuple[str, Area]] = [
    ("red", (_LAB, [(2, [0], "")])), ("red", (_DAT, [(2, [1], 'selected="0"')])),
]  # fmt: skip
# case: (base, the row fields' forms, changes to the layout, attributes of the table)
CASES: dict[str, tuple[str, str, tuple[str, ...], str]] = {
    "head_r1": ("r1", "cc", (), _HEAD),
    "head_r1_tab": ("r1", "tt", (), _HEAD),
    "head_r1_out": ("r1", "oo", (), _HEAD),
    "head_r1_tc": ("r1", "tc", (), _HEAD),
    "head_rc": ("rc", "cc", (), _HEAD),
    "head_rc_tab": ("rc", "tt", (), _HEAD),
    "head_c1": ("c1", "c", (), _HEAD),
    "head_c1_tab": ("c1", "t", (), _HEAD),
    "head_r1_alone": ("r1", "cc", ("alone",), _HEAD),
    "head_r1_alone_tab": ("r1", "tt", ("alone",), _HEAD),
    "head_rc_alone": ("rc", "cc", ("alone",), _HEAD),
    "head_rc_alone_tab": ("rc", "tt", ("alone",), _HEAD),
    "head_rc_rows": ("rc", "cc", ("v2",), _HEAD),
    "head_rc_rows_tab": ("rc", "tt", ("v2",), _HEAD),
    "head_rc_merge": ("rc", "tt", ("merge",), _HEAD),
    "head_rc_classic": ("rc", "tt", (), f'{_HEAD} gridDropZones="1"'),
    "head_rc_values": ("rc", "", ("values",), _HEAD),
    "head_rc_values_rows": ("rc", "", ("values", "rows"), _HEAD),
    "titles_r1": ("r1", "cc", (), 'fieldPrintTitles="1"'),
    "titles_r1_tab": ("r1", "tt", (), 'fieldPrintTitles="1"'),
    "titles_no_labels": ("r1", "tt", ("no item titles",), ""),
    "break_outer": ("r1", "cc", ("break 0",), ""),
    "break_inner": ("r1", "tt", ("break 1",), ""),
    "break_total": ("r1", "tt", ("break 0",), ""),
    "unpreserved": ("r1", "cc", ("formats", "cells"), 'preserveFormatting="0"'),
    "unpreserved_plain": ("r1", "cc", ("cells",), 'preserveFormatting="0"'),
    "preserved_plain": ("r1", "cc", ("cells",), ""),
    "unsaved": ("r1", "cc", ("unsaved",), ""),
    "flags": ("r1", "cc", (), _FLAGS),
}


def _table(xml: str, case: str) -> str:
    _, forms, options, attributes = CASES[case]
    if "values" in options:
        xml = pivot_mixed_forms._classic(xml, options).replace(' gridDropZones="1"', "")
    else:
        xml = pivot_mixed_forms._mixed(xml, forms, options)
    if "v2" in options:
        xml = pivot_forms_more._values_on_rows(xml, 2)
    for option in options:
        if option.startswith("break "):
            rows = [m for m in pivot_mixed_forms._FIELD.finditer(xml) if 'axis="axisRow"' in m[0]]
            m = rows[int(option[-1])]
            body = m[0].replace("<pivotField ", '<pivotField insertPageBreak="1" ', 1)
            xml = xml[: m.start()] + body + xml[m.end() :]
    if "no item titles" in options:
        xml = xml.replace(' itemPrintTitles="1"', "")
    if attributes:
        xml = xml.replace(' name="PT"', f' {attributes} name="PT"', 1)
    return xml


def _base(case: str) -> bytes:
    base, _, options, _ = CASES[case]
    path = pivot_collapsed_columns._BASES["c1"] if base == "c1" else pivot_mixed_forms._BASES[base]
    data = pivot_formats.template("compact", _FORMATS if "formats" in options else [],
                                  {"own": True} if "cells" in options else {}, base=path
                                  )  # fmt: skip
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            text = body.decode("utf-8") if info.filename.endswith(".xml") else ""
            if re.fullmatch(r"xl/pivotTables/pivotTable\d+\.xml", info.filename):
                body = _table(text, case).encode("utf-8")
            elif "pivotCacheDefinition" in info.filename and text:
                if "unsaved" in options:
                    text = text.replace(" refreshedBy=", ' saveData="0" refreshedBy=', 1)
                    body = text.encode("utf-8")
            elif info.filename == "xl/worksheets/sheet2.xml" and "cells" in options:
                last = len(re.findall("<xf ", re.search(  # the filled format, the italic before it
                    r"<cellXfs.*?</cellXfs>", src.read("xl/styles.xml").decode("utf-8"),
                    re.S)[0])) - 1  # type: ignore[index]  # fmt: skip
                for ref, style in (("B6", last), ("A7", last), ("C8", last - 1)):
                    text, n = re.subn(rf'<c r="{ref}"(?: s="\d+")?', f'<c r="{ref}" s="{style}"',
                                      text)  # fmt: skip
                    assert n == 1, ref
                body = text.encode("utf-8")
            dst.writestr(info, body)
    return out.getvalue()


def records(data: bytes) -> list[list[str]]:
    """``capture.pivot_layout_options``', the sheet's page breaks and the defined names."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        book = z.read("xl/workbook.xml").decode("utf-8")
        sheet = z.read("xl/worksheets/sheet2.xml").decode("utf-8")
    names = re.findall(r"<definedName\b.*?</definedName>", book)
    breaks = re.findall(r"<(?:row|col)Breaks\b.*?</(?:row|col)Breaks>", sheet)
    setup = re.findall(r"<sheetPr\b.*?(?:/>|</sheetPr>)", sheet)
    more = [("name", names), ("breaks", breaks), ("sheetPr", setup)]
    said = [[kind, "", text] for kind, texts in more for text in texts]
    return [*pivot_layout_options.records(data), *said]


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
        f"{SUITE}: open a workbook whose pivot table has an option of the PivotTable Options "
        "dialog set, refresh the pivot table and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_table_options.tsv`` and its job."""
    method = [
        "method: the job beside this file opens a copy of each case's base (written by",
        "  capture/pivot_table_options.py from a table Excel built), refreshes the pivot",
        "  table (refresh_pivot) and saves an .xlsx copy",
    ]
    return apply_job.read(SUITE, "capture/pivot_table_options.py", method, job, result,
                          _steps(), records)  # fmt: skip


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_table_options.tsv``."""
    method = (
        "each case's base (written by capture/pivot_table_options.py from a table Excel for "
        "Windows built) opened, the pivot table refreshed through AppleScript (refresh table), "
        "and an .xlsx copy saved"
    )
    return pivot_totals.mac_refreshes(SUITE, "capture/pivot_table_options.py", list(CASES),
                                      _base, lambda _: None, method, records)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
