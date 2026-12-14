"""Which element of a pivot style Excel draws in each cell of a pivot table.

    uv run python -m capture.pivot_regions write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.pivot_regions read JOB_DIR RESULT_DIR  # windows/pivot_regions.tsv
    uv run python -m capture.pivot_regions mac                      # pivot_regions.tsv
    uv run python -m capture.pivot_regions write-more JOB_ID OUT_DIR  # the second Windows job
    uv run python -m capture.pivot_regions read-more JOB_DIR RESULT_DIR

Each case's base is a table Excel laid out, committed by another capture (:data:`BASES`: compact,
outline and tabular form, two row fields with subtotals, a column field, a page field), given the
custom pivot style ``Probe`` (its cells' own formats and the table's ``formats`` dropped, so
that only the style fills them): one element of each type, each a solid fill of its own
(:func:`color`), and ``pivotTableStyleInfo`` naming it with the row and column headers and the
last column shown, the stripes on (``*_stripes``), the column stripes alone
(``*_column_stripes``) or none; beside the three forms, a table of three row fields, of two
column fields, with the values field on the rows, and with two data fields on the columns.
Each case is opened and every cell of A1:J36 on sheet ``Pivot`` is read while open as the fill
Excel displays (Windows: the job's ``read_format`` with ``display``, an operation listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md;
the Mac: AppleScript's ``display format``). Recorded per cell: the element whose fill it shows,
``none`` for no fill, or the color itself when it is no element's.

The second suite, ``pivot_regions_more`` (Windows only), has Excel lay each case out again
(:data:`LAID`: blank lines, the style's flags off, three page fields over two columns or rows,
field headers off, three and four row fields with subtotal rows), reads A1:N60 the same way and
keeps the copy Excel saved, whose stored layout the reader takes.
"""

from __future__ import annotations

import datetime
import io
import json
import re
import subprocess
import zipfile
from collections.abc import Collection, Mapping
from pathlib import Path

from capture import apply_job, cli
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.fixtures import strip
from capture.paths import write_capture
from capture.pivot_load import anonymous
from capture.probe import CAPTURES, CONTAINER, ROOT, TIME_LIMIT, excel_version
from xlio._tables import _ELEMENT_TYPES

SUITE = "pivot_regions"
FILES = ROOT / "tests" / "files"
BASES = {
    "compact": "pivot_field_moves/one.xlsx",
    "outline": "pivot_header_labels/out_page.before.xlsx",
    "tabular": "pivot_field_moves/tabular.xlsx",
}
MORE = {
    "deep": "pivot_conditions/deep.xlsx",  # three row fields
    "columns": "pivot_conditions/columns.xlsx",  # two column fields
    "values_rows": "pivot_build_options/values_rows.before.xlsx",  # the values field on rows
    "values_columns": "pivot_build_options/values_first.before.xlsx",  # two data fields
}
BASES.update(MORE)
CASES = [f"{form}{s}" for form in ("compact", "outline", "tabular") for s in ("", "_stripes")]
CASES += [*MORE, "compact_column_stripes", "columns_stripes"]
RANGE = "A1:J36"
COLUMNS = ["case", "cell", "element"]


def color(k: int) -> str:
    """The fill of the ``k``-th element type: RRGGBB, each distinct and none white or black."""
    return f"{0x20 + 7 * k:02X}{(0x90 + 29 * k) % 0xE0 + 0x10:02X}{(0xD0 - 5 * k):02X}"


ELEMENTS = {color(k): name for k, name in enumerate(_ELEMENT_TYPES)}


def _border(k: int) -> str:
    """The element's border: medium outer edges and thin inner lines, all in its color."""

    def side(edge: str, style: str) -> str:
        return f'<{edge} style="{style}"><color rgb="FF{color(k)}"/></{edge}>'

    outer = "".join(side(e, "medium") for e in ("left", "right", "top", "bottom"))
    inner = "".join(side(e, "thin") for e in ("vertical", "horizontal"))
    return f"<border>{outer}{inner}</border>"


def _style(
    kept: Collection[str] | None = None,
    borders: bool = False,
    sizes: Mapping[str, int] | None = None,
) -> tuple[bytes, bytes, int]:
    """The style's differential formats, its ``tableStyle`` elements and their count.

    ``kept``: the element types the style lists (all of them when ``None``); ``borders``: each
    format sets the element's border (:func:`_border`) as well as its fill; ``sizes``: a band
    size (``size``) for the elements named.
    """
    dxfs = "".join(
        f'<dxf><fill><patternFill patternType="solid"><bgColor rgb="FF{color(k)}"/>'
        f"</patternFill></fill>{_border(k) if borders else ''}</dxf>"
        for k in range(len(_ELEMENT_TYPES))
    )
    listed = [(k, n) for k, n in enumerate(_ELEMENT_TYPES) if kept is None or n in kept]
    size = sizes or {}
    elements = "".join(
        f'<tableStyleElement type="{name}"'
        + (f' size="{size[name]}"' if name in size else "")
        + f' dxfId="{{base}}{k}"/>'
        for k, name in listed
    )
    return dxfs.encode(), elements.encode(), len(listed)


def _base(case: str) -> bytes:
    form = next(k for k in sorted(BASES, key=len, reverse=True) if case.startswith(k))
    rows = case.endswith("_stripes") and not case.endswith("column_stripes")
    return _probe((FILES / BASES[form]).read_bytes(), rows, case.endswith("_stripes"))


def _probe(
    data: bytes,
    rows: bool,
    columns: bool,
    flags: bool = True,
    attributes: bytes = b"",
    kept: Collection[str] | None = None,
    borders: bool = False,
    sizes: Mapping[str, int] | None = None,
) -> bytes:
    """``data`` with the style ``Probe``, its stripes and other flags shown as given, and
    ``attributes`` added to the table's ``pivotTableDefinition``."""
    shown = b"1" if flags else b"0"
    dxfs, elements, listed = _style(kept, borders, sizes)
    out = io.BytesIO()
    with zipfile.ZipFile(io.BytesIO(data)) as src, zipfile.ZipFile(out, "w") as dst:
        for info in src.infolist():
            body = src.read(info)
            if info.filename == "xl/styles.xml":
                m = re.search(rb'<dxfs count="(\d+)"\s*/>|<dxfs count="(\d+)">', body)
                base = int((m[1] or m[2]) if m else b"0")
                if m is None or m[1] is not None:
                    new = b'<dxfs count="%d">' % (base + len(_ELEMENT_TYPES)) + dxfs + b"</dxfs>"
                    body = body.replace(m[0], new) if m else body.replace(
                        b"<tableStyles", new + b"<tableStyles", 1)  # fmt: skip
                else:
                    body = body.replace(m[0], b'<dxfs count="%d">' % (base + len(_ELEMENT_TYPES)))
                    body = body.replace(b"</dxfs>", dxfs + b"</dxfs>", 1)
                numbered = re.sub(
                    rb'dxfId="\{base\}(\d+)"',
                    lambda n, base=base: b'dxfId="%d"' % (base + int(n[1])),
                    elements,
                )
                style = (
                    b'<tableStyle name="Probe" pivot="1" table="0" count="%d">' % listed
                    + numbered
                    + b"</tableStyle>"
                )
                body = re.sub(
                    rb'<tableStyles count="(\d+)"([^>]*?)(/?)>',
                    lambda t, style=style: (
                        b'<tableStyles count="%d"%s>%s%s'
                        % (int(t[1]) + 1, t[2], style, b"</tableStyles>" if t[3] else b"")
                    ),
                    body,
                    count=1,
                )
            elif info.filename.startswith("xl/worksheets/sheet"):
                # the cells' own formats and conditional formats would cover the style's fills
                body = re.sub(rb'(<c\b[^>]*?) s="\d+"', rb"\1", body)
                body = re.sub(rb"<conditionalFormatting\b.*?</conditionalFormatting>", b"", body,
                              flags=re.S)  # fmt: skip
                body = re.sub(rb"<x14:conditionalFormattings>.*?</x14:conditionalFormattings>",
                              b"", body, flags=re.S)  # fmt: skip
            elif info.filename.startswith("xl/pivotTables/pivotTable"):
                body = re.sub(rb"<formats\b[^>]*>.*?</formats>", b"", body, flags=re.S)
                body = re.sub(rb"<conditionalFormats\b[^>]*>.*?</conditionalFormats>", b"", body,
                              flags=re.S)  # fmt: skip
                body = re.sub(
                    rb"<pivotTableStyleInfo\b[^>]*/>",
                    b'<pivotTableStyleInfo name="Probe" showRowHeaders="' + shown
                    + b'" showColHeaders="' + shown + b'" showRowStripes="' + b"01"[rows:rows + 1]
                    + b'" showColStripes="' + b"01"[columns:columns + 1]
                    + b'" showLastColumn="' + shown + b'"/>',
                    body,
                )  # fmt: skip
                if attributes:
                    body = body.replace(b"<pivotTableDefinition ", b"<pivotTableDefinition "
                                        + attributes + b" ", 1)  # fmt: skip
            dst.writestr(info, body, compress_type=zipfile.ZIP_DEFLATED)
    return out.getvalue()


def bases(folder: Path) -> dict[str, Path]:
    """Each case's base written into ``folder``."""
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case in CASES:
        path = folder / f"{case}.xlsx"
        path.write_bytes(_base(case))
        out[case] = path
    return out


def _named(rgb: str | None) -> str:
    if rgb is None:
        return "none"
    return ELEMENTS.get(rgb.upper(), rgb.upper())


def _cell(row: int, column: int) -> str:
    return f"{chr(ord('A') + column)}{row + 1}"


def _steps() -> dict[str, list[dict[str, object]]]:
    read = {"op": "read_format", "range": f"Pivot!{RANGE}", "props": ["interior.color",
            "interior.pattern"], "display": True}  # fmt: skip
    return {case: [read] for case in CASES}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = f"{SUITE}: open each workbook and read the fill Excel displays in each cell"
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def _windows_fill(cell: dict[str, object]) -> str | None:
    if cell.get("interior.pattern") in (-4142, "xlNone", None):
        return None
    value = cell.get("interior.color")
    if not isinstance(value, (int, float)):
        return None
    value = int(value)
    return f"{value & 0xFF:02X}{(value >> 8) & 0xFF:02X}{(value >> 16) & 0xFF:02X}"  # BGR


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_regions.tsv`` from the job's result."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    lines = []
    for case, wb in zip(CASES, outcome["workbooks"], strict=True):
        step = next(st for st in wb["steps"] if st.get("op") == "read_format")
        if step["status"] != "ok":
            lines.append("\t".join([case, "", f"refused: {step['status']}"]))
            continue
        for r, row in enumerate(step["result"]["cells"]):
            for c, cell in enumerate(row):
                lines.append("\t".join([case, _cell(r, c), _named(_windows_fill(cell))]))
    head = [
        f"# suite: {SUITE} (capture/pivot_regions.py write, read); Excel for Windows",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in json.dumps(outcome.get("header", {}), indent=2).splitlines()),
        "# method: the job beside this file opens each case's base (written by",
        "#   capture/pivot_regions.py) and reads each cell's displayed fill (read_format, display)",
        "\t".join(COLUMNS),
    ]
    folder = CAPTURES / "windows"
    write_capture(folder / f"{SUITE}.tsv", head + lines)
    (folder / f"{SUITE}.job.json").write_text(
        (job / "job.json").read_text(encoding="utf-8"), encoding="utf-8"
    )
    return folder / f"{SUITE}.tsv"


MORE_SUITE = "pivot_regions_more"
MORE_RANGE = "A1:N60"
KEPT = FILES / "pivot_regions"
_REGION = {"field": "Region"}
LAID: dict[str, tuple[str, bool, bool, bytes, list[dict[str, object]]]] = {
    # case: base, row stripes, column stripes, the table's added attributes, settings
    "blank_compact": ("compact", True, False, b"", [{**_REGION, "blank_line": True}]),
    "blank_tabular": ("tabular", True, False, b"", [{**_REGION, "blank_line": True}]),
    "flags_off_compact": ("compact", True, True, b"", []),
    "flags_off_tabular": ("tabular", True, True, b"", []),
    "pages_down": (
        "compact",
        False,
        False,
        b'pageWrap="2"',
        [
            {"field": "Size", "orientation": "filters"},
            {"field": "Units", "orientation": "filters"},
        ],
    ),
    "pages_over": (
        "compact",
        False,
        False,
        b'pageWrap="2" pageOverThenDown="1"',
        [
            {"field": "Size", "orientation": "filters"},
            {"field": "Units", "orientation": "filters"},
        ],
    ),
    "no_headers_compact": ("compact", True, False, b'showHeaders="0"', []),
    "no_headers_tabular": ("tabular", True, False, b'showHeaders="0"', []),
    "subtotals_tabular": (
        "deep",
        True,
        False,
        b"",
        [
            {"row_axis_layout": "tabular"},
            {"field": "Size", "orientation": "rows", "position": 4},
        ],
    ),
    "subtotals_outline": (
        "deep",
        True,
        False,
        b"",
        [
            {"row_axis_layout": "outline"},
            {**_REGION, "subtotal_location": "bottom"},
            {"field": "Product", "subtotal_location": "bottom"},
        ],
    ),
}
"""The cases Excel lays out again before reading: each base given ``Probe`` (``flags_off_*``
with the row and column headers and the last column not shown), the attributes written into its
``pivotTableDefinition`` (``pageWrap``, ``pageOverThenDown``, ``showHeaders``), then on Windows
the settings applied (``pivot_settings``) and the table refreshed (``refresh_pivot``), which lays
it out from them."""


def more_bases(folder: Path) -> dict[str, Path]:
    """Each laid-out case's base written into ``folder``."""
    folder.mkdir(parents=True, exist_ok=True)
    out = {}
    for case, (base, rows, columns, attributes, _) in LAID.items():
        data = (FILES / BASES[base]).read_bytes()
        flags = not case.startswith("flags_off")
        out[case] = folder / f"{case}.xlsx"
        out[case].write_bytes(_probe(data, rows, columns, flags, attributes))
    return out


def _more_steps() -> dict[str, list[dict[str, object]]]:
    read = {"op": "read_format", "range": f"Pivot!{MORE_RANGE}", "props": ["interior.color",
            "interior.pattern"], "display": True}  # fmt: skip
    out: dict[str, list[dict[str, object]]] = {}
    for case, (*_, settings) in LAID.items():
        steps: list[dict[str, object]] = []
        if settings:
            steps.append({"op": "pivot_settings", "pivot": "PT", "settings": settings})
        out[case] = [*steps, {"op": "refresh_pivot", "pivot": "PT"}, read]
    return out


def more_write(job_id: str, out: Path) -> Path:
    """The second Windows job's folder."""
    purpose = (
        f"{MORE_SUITE}: open each workbook, apply the case's pivot settings, refresh the pivot "
        "table, read the fill Excel displays in each cell and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _more_steps(), more_bases(out / f"{job_id}.bases"))


def more_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/pivot_regions_more.tsv``, its job, and the copies Excel saved
    (``tests/files/pivot_regions/<case>.xlsx``, stripped)."""
    outcome = json.loads((result / "result.json").read_text(encoding="utf-8"))
    if outcome.get("status") != "ok":
        raise SystemExit(f"the job did not end ok: {outcome.get('status')!r}")
    KEPT.mkdir(parents=True, exist_ok=True)
    lines = []
    for k, (case, wb) in enumerate(zip(LAID, outcome["workbooks"], strict=True)):
        failed = next((st for st in wb["steps"] if st["status"] != "ok"), None)
        if failed is not None:
            error = str(failed.get("result") or failed["status"]).replace("\t", " ")[:200]
            lines.append("\t".join([case, "", "refused: " + error.replace("\n", " ")]))
            continue
        saved = result / "artifacts" / f"case{k:02d}.saved.xlsx"
        (KEPT / f"{case}.xlsx").write_bytes(strip(anonymous(saved.read_bytes())))
        step = next(st for st in wb["steps"] if st.get("op") == "read_format")
        for r, row in enumerate(step["result"]["cells"]):
            for c, cell in enumerate(row):
                lines.append("\t".join([case, _cell(r, c), _named(_windows_fill(cell))]))
    head = [
        f"# suite: {MORE_SUITE} (capture/pivot_regions.py write-more, read-more); "
        "Excel for Windows",
        "# header (the job's result, copied whole):",
        *("#   " + line for line in json.dumps(outcome.get("header", {}), indent=2).splitlines()),
        "# method: the job beside this file opens each case's base (written by",
        "#   capture/pivot_regions.py), applies its pivot settings (pivot_settings), refreshes the",
        "#   pivot table (refresh_pivot), reads each cell's displayed fill (read_format, display)",
        "#   and saves a copy, kept stripped as tests/files/pivot_regions/<case>.xlsx",
        "\t".join(COLUMNS),
    ]
    folder = CAPTURES / "windows"
    write_capture(folder / f"{MORE_SUITE}.tsv", head + lines)
    (folder / f"{MORE_SUITE}.job.json").write_bytes((job / "job.json").read_bytes())
    return folder / f"{MORE_SUITE}.tsv"


_READ = """on run argv
	set xlPath to item 1 of argv
	set xlName to do shell script "basename " & quoted form of xlPath
	set out to ""
	tell application "Microsoft Excel"
		set display alerts to false
		try
			open workbook workbook file name xlPath
			set ws to worksheet "Pivot" of workbook xlName
			repeat with r from 1 to 36
				repeat with c from 1 to 10
					set f to display format of (cell c of row r of range "A1:J36" of ws)
					set i to interior object of f
					set p to pattern of i
					set k to color of i
					set out to out & r & "," & c & "," & p & ","
					set out to out & (item 1 of k) & "," & (item 2 of k) & ","
					set out to out & (item 3 of k) & linefeed
				end repeat
			end repeat
			close workbook xlName saving no
		on error errMsg number errNum
			if exists workbook xlName then close workbook xlName saving no
			set display alerts to true
			error errMsg number errNum
		end try
		set display alerts to true
	end tell
	return out
end run
"""


def mac() -> Path:
    """The Mac capture: ``tests/captures/pivot_regions.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    script = CONTAINER / "xlio_pivot_regions.applescript"
    script.write_text(_READ, encoding="utf-8")
    built = bases(CONTAINER / "pivot_regions_bases")
    lines = []
    try:
        for case in CASES:
            run = subprocess.run(
                ["osascript", str(script), str(built[case])], capture_output=True, text=True,
                timeout=int(TIME_LIMIT) * 4, check=False,
            )  # fmt: skip
            if run.returncode != 0:
                lines.append("\t".join([case, "", "refused: " + run.stderr.strip()[:200]]))
                continue
            for line in run.stdout.splitlines():
                if not line.strip():
                    continue
                r, c, pattern, red, green, blue = line.split(",")
                rgb = f"{int(red):02X}{int(green):02X}{int(blue):02X}"
                # an element's color names it whatever pattern the Mac reports with it
                named = ELEMENTS.get(rgb) or ("none" if pattern == "pattern none" else rgb)
                raw = f"{pattern} {rgb}"
                lines.append("\t".join([case, _cell(int(r) - 1, int(c) - 1), named, raw]))
            print(case, flush=True)
    finally:
        script.unlink(missing_ok=True)
        for path in built.values():
            path.unlink(missing_ok=True)
    head = [
        f"# suite: {SUITE} (capture/pivot_regions.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's base (written by "
        "capture/pivot_regions.py) opened and each cell's displayed fill read through "
        "AppleScript (display format); raw: the pattern and color it reported",
        "\t".join([*COLUMNS, "raw"]),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "write-more": (more_write, ["job_id", "out:path"], "write the second Windows job's folder"),
        "read-more": (more_read, ["job:path", "result:path"], "read the second job's result"),
    })  # fmt: skip
