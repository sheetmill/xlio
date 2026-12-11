"""How Excel for Windows writes a hyperlink, table, conditional format or validation it adds.

    uv run python -m capture.add_ops write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.add_ops read JOB_DIR RESULT_DIR  # .../windows/add_ops.tsv

Each case opens a copy of a base XlsxWriter builds (sheet ``Data``: a header row ``One``, ``Two``,
``Three`` and numbers in A2:C6; sheet ``Lists`` with two values), applies the job format's
``add_hyperlink``, ``add_table``, ``add_conditional_format`` or ``add_data_validation`` (version 1,
as listed at
https://github.com/sheetmill/sheetmill/blob/6fd4ff02cfcef659d9aad7e5c33f8a6fc57f355a/docs/capture-jobs.md;
Windows only, as the format says) and saves an ``.xlsx`` copy. Two cases add two rules in turn,
to show which comes first. Recorded per case: what ``capture/add_parts.py`` records, and the cell
formats and styles, which show Excel applying the Hyperlink cell style to a link's cells as it
adds one (the format does not state it).
"""

from __future__ import annotations

import io
import re
import zipfile
from pathlib import Path

from capture import add_parts, apply_job, clear_ops, cli

SUITE = "add_ops"
RED_TEXT = 156 + 6 * 65536  # 9C0006, as r + 256 g + 65536 b
PINK = 255 + 199 * 256 + 206 * 65536  # FFC7CE
RED = {"font": {"color": RED_TEXT}, "interior": {"color": PINK}}


def _base(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    ws.write_row(0, 0, ["One", "Two", "Three"])
    for r in range(1, 6):
        ws.write_row(r, 0, [r * 3 + c for c in range(3)])
    lists = wb.add_worksheet("Lists")
    lists.write_column(0, 0, ["Open", "Closed"])
    wb.close()


def _cf(cells: str, kind: str, **keys: object) -> dict[str, object]:
    return {"op": "add_conditional_format", "range": f"Data!{cells}", "type": kind, **keys}


def _dv(cells: str, kind: str, **keys: object) -> dict[str, object]:
    return {"op": "add_data_validation", "range": f"Data!{cells}", "type": kind, **keys}


CASES: dict[str, list[dict[str, object]]] = {
    "link url": [{"op": "add_hyperlink", "range": "Data!A1", "address": "https://example.com/a",
                  "text_to_display": "https://example.com/a"}],
    "link place": [{"op": "add_hyperlink", "range": "Data!B2", "sub_address": "Lists!A1",
                    "screen_tip": "back"}],
    "link range": [{"op": "add_hyperlink", "range": "Data!A2:B3",
                    "address": "https://example.com/b"}],
    "table": [{"op": "add_table", "range": "Data!A1:C6", "has_headers": True}],
    "table named": [{"op": "add_table", "range": "Data!A1:C6", "has_headers": True,
                     "name": "Sales", "style": ""}],
    "cf cell value": [_cf("A2:A6", "cell_value", operator="greater", formula1="=5", format=RED)],
    "cf two": [_cf("A2:A6", "cell_value", operator="greater", formula1="=5", format=RED),
               _cf("B2:B6", "expression", formula1="=$B2>3", format=RED)],
    "cf two same range": [_cf("A2:A6", "duplicate_values", format=RED),
                          _cf("A2:A6", "top10", rank=2, format=RED)],
    "cf color scale": [_cf("C2:C6", "color_scale", points=[
        {"type": "min", "color": 0x6B69F8}, {"type": "percentile", "value": 50, "color": 0x84EBFF},
        {"type": "max", "color": 0x7BBE63}])],
    "cf data bar": [_cf("C2:C6", "data_bar", color=0xC68E63)],
    "cf icon set": [_cf("C2:C6", "icon_set", icons="3TrafficLights1")],
    "cf text": [_cf("A1:C1", "text", text="x", text_operator="contains", format=RED)],
    "dv list": [_dv("A2:A6", "list", formula1="Open,Closed")],
    "dv whole": [_dv("B2:B6", "whole", operator="between", formula1="0", formula2="10",
                     alert_style="warning", input_title="Count", input_message="0 to 10")],
    "dv elsewhere": [_dv("C2:C6", "list", formula1="=Lists!$A$1:$A$2")],
}  # fmt: skip


def records(data: bytes) -> list[list[str]]:
    """``add_parts.records``, every cell of ``Data`` and the cell formats and styles."""
    out = add_parts.records(data)
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        styles = z.read("xl/styles.xml").decode()
        for name in ("cellStyleXfs", "cellStyles", "fonts"):
            m = re.search(rf"<{name}\b.*?</{name}>", styles, re.S)
            out.append(["styles", name, clear_ops._one_line(m[0]) if m else "absent"])
        m = re.search(r"<cellXfs\b.*?</cellXfs>", styles, re.S)
        out.append(["styles", "cellXfs whole", clear_ops._one_line(m[0]) if m else "absent"])
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("add_ops: open a workbook, add a hyperlink, table, conditional format or data "
               "validation through the object model and save an .xlsx copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    base = out / "add_ops_base.xlsx"
    _base(base)
    return apply_job.write(job_id, out, purpose, CASES, base)


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/add_ops.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of the base (built by",
              "  capture/add_ops.py) per case, adds what the case says through the",
              "  object model and saves an .xlsx copy"]  # fmt: skip
    return apply_job.read(SUITE, "capture/add_ops.py", method, job, result, CASES, records)


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
