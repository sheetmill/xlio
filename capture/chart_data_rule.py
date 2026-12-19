"""Insert > Chart's data rule: where series, names and categories come from, by the range's shape.

    uv run python -m capture.chart_data_rule write JOB_ID OUT_DIR     # the Windows job
    uv run python -m capture.chart_data_rule read JOB_DIR RESULT_DIR  # windows/<suite>.tsv
    uv run python -m capture.chart_data_rule mac                      # <suite>_mac.tsv

The workbook (``tests/files/drawings/chart_data_rule_base.xlsx``): sheet ``Data`` holds one block a
range (``RANGES``): more rows than columns, more columns than rows, square, a blank top-left cell,
number headers (with a text and a blank top-left cell), dates down the first column, numbers alone,
one row, one column, numbers down the first column under text headers, a table's range, and a
hidden row inside. Each case selects its range and inserts a chart as a person does: a column
chart and a scatter chart (with markers), each the first of its gallery. On Windows by the ribbon's
key tips (the job format's ``press_keys``: Alt, N, ``C1`` or ``D``, Enter), on the Mac by Insert >
Chart > Column or X Y (Scatter) and Return, through System Events, as ``chart_template`` does.

Recorded of each saved workbook (``rows``): for each chart part its sheet and drawing object, a
digest of the part, and for each series each data source: its kind (``numRef``, ``strRef``,
``multiLvlStrRef``, ``numLit``, ``strLit``), the reference, the cache's ``formatCode`` and
``ptCount``, and every point written (index, its own ``formatCode`` if any, its value), level by
level; then the chart's ``plotVisOnly``, ``dispBlanksAs`` and ``pivotSource``, titles read from
cells, the extensions a series or the chart carries by their ``uri``, and the part names. Nothing
here drives Excel unless told to.
"""

from __future__ import annotations

import hashlib
import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path
from typing import Any

from capture import chart_template, cli, drawing_books

SUITE = "chart_data_rule"
BOOK = drawing_books.FILES / "chart_data_rule_base.xlsx"
COLUMNS = "part\twhere\tfield\tvalues"
RANGES = {
    "tall": "A1:C8",
    "wide": "A10:H12",
    "square": "A14:C16",
    "blank_corner": "A18:C22",
    "number_headers": "A24:C28",
    "number_headers_blank": "A30:C34",
    "dates_first": "A36:C40",
    "numbers_only": "A42:C46",
    "one_row": "A48:E48",
    "one_column": "A50:A55",
    "numbers_first": "A57:C61",
    "table": "A63:C67",
    "hidden_row": "A69:C74",
}
KINDS = {"column": (["C1"], "Column"), "scatter": (["D"], "X Y (Scatter)")}
# case: its range, and the chart's kind
CASES = {f"{kind}_{name}": (cells, kind) for kind in KINDS for name, cells in RANGES.items()}

C = "{http://schemas.openxmlformats.org/drawingml/2006/chart}"
_SOURCES = ("tx", "cat", "val", "xVal", "yVal", "bubbleSize")
_KINDS = ("numRef", "strRef", "multiLvlStrRef", "numLit", "strLit")


def _local(tag: str) -> str:
    return tag.rsplit("}", 1)[-1]


def _points(cache: ET.Element) -> list[str]:
    out = []
    for pt in cache.iter():
        if _local(pt.tag) != "pt":
            continue
        v = next((e.text or "" for e in pt if _local(e.tag) == "v"), "")
        fmt = pt.get("formatCode")
        out.append(f"{pt.get('idx')}{'' if fmt is None else '|' + fmt}={v}")
    return out


def _source(element: ET.Element) -> list[str]:
    kind = next((e for e in element if _local(e.tag) in _KINDS), None)
    if kind is None:  # a name typed as text: c:tx/c:v
        v = next((e.text or "" for e in element if _local(e.tag) == "v"), None)
        return [f"text\t{v}"] if v is not None else ["none"]
    name = _local(kind.tag)
    f = next((e.text or "" for e in kind if _local(e.tag) == "f"), "")
    out = [f"{name}\tf\t{f}"]
    if name in ("numLit", "strLit"):
        holder, label = kind, name
    else:
        holder = next((e for e in kind if _local(e.tag).endswith("Cache")), None)
        if holder is None:
            return [*out, "no cache"]
        label = _local(holder.tag)
    fmt = next((e.text or "" for e in holder if _local(e.tag) == "formatCode"), None)
    count = next((e.get("val") for e in holder if _local(e.tag) == "ptCount"), None)
    out.append(f"{label}\tformatCode={fmt}\tptCount={count}")
    levels = [e for e in holder if _local(e.tag) == "lvl"]
    if levels:
        out += [f"lvl{k}\t" + " ".join(_points(lvl)) for k, lvl in enumerate(levels)]
    else:
        out.append("pts\t" + " ".join(_points(holder)))
    return out


def _targets(z: zipfile.ZipFile, rels: str, folder: str) -> dict[str, str]:
    """A part's relationships to ``folder`` (``drawings``, ``charts``): id to target's file name."""
    out = {}
    for rel in re.findall(rb"<Relationship\b[^>]*>", z.read(rels)):
        rid = re.search(rb'\bId="([^"]+)"', rel)
        target = re.search(rb'\bTarget="(?:\.\./|/xl/)' + folder.encode() + rb'/([^"]+)"', rel)
        if rid and target:
            out[rid.group(1).decode()] = target.group(1).decode()
    return out


def _owners(z: zipfile.ZipFile) -> dict[str, str]:
    """Each chart part's sheet part and drawing object name."""
    names = set(z.namelist())
    holder = {}
    for sheet in sorted(
        n for n in names if re.fullmatch(r"xl/(worksheets|chartsheets)/\w+\.xml", n)
    ):
        rels = sheet.replace("sheets/", "sheets/_rels/") + ".rels"
        if rels in names:
            for target in _targets(z, rels, "drawings").values():
                holder["xl/drawings/" + target] = sheet.removeprefix("xl/")
    out: dict[str, str] = {}
    for drawing, sheet in holder.items():
        rels = drawing.replace("drawings/", "drawings/_rels/") + ".rels"
        if rels not in names:
            continue
        charts = _targets(z, rels, "charts")
        xml = z.read(drawing).decode("utf-8")
        for frame in re.findall(r"<(?:\w+:)?graphicFrame\b.*?</(?:\w+:)?graphicFrame>", xml, re.S):
            name = re.search(r'<(?:\w+:)?cNvPr [^>]*name="([^"]*)"', frame)
            rid = re.search(r'<(?:\w+:)?chart [^>]*r:id="([^"]+)"', frame)
            if name and rid and rid.group(1) in charts:
                out["xl/charts/" + charts[rid.group(1)]] = f"{sheet}:{name.group(1)}"
    return out


def rows(case: str, path: Path) -> list[str]:
    """The saved workbook's charts, as lines (see the module's docstring)."""
    out = []
    with zipfile.ZipFile(path) as z:
        owners = _owners(z)
        for part in sorted(n for n in z.namelist() if re.fullmatch(r"xl/charts/chart\d+\.xml", n)):
            data = z.read(part)
            root = ET.fromstring(data)
            head = f"{part}\t{owners.get(part, '')}"
            out.append(f"{head}\tsha256\t{hashlib.sha256(data).hexdigest()[:16]}")
            for e in root.iter():
                tag = _local(e.tag)
                if tag in ("plotVisOnly", "dispBlanksAs"):
                    out.append(f"{head}\t{tag}\t{e.get('val')}")
                if tag == "pivotSource":
                    name = next((x.text for x in e if _local(x.tag) == "name"), "")
                    out.append(f"{head}\tpivotSource\t{name}")
            for k, title in enumerate(root.iter(f"{C}title")):
                tx = next((e for e in title if _local(e.tag) == "tx"), None)
                if tx is not None and any(_local(e.tag) == "strRef" for e in tx):
                    out += [f"{head}\ttitle{k}\ttx\t{line}" for line in _source(tx)]
            for k, ser in enumerate(root.iter(f"{C}ser")):
                for element in ser:
                    tag = _local(element.tag)
                    if tag in _SOURCES:
                        for line in _source(element):
                            out.append(f"{head}\tser{k}\t{tag}\t{line}")
                    if tag == "extLst":
                        for ext in element:
                            out.append(
                                f"{head}\tser{k}\text\t{ext.get('uri')}\t"
                                + re.sub(r"\s+", " ", ET.tostring(ext, encoding="unicode"))[:400]
                            )
            for ext in (
                e
                for e in root.iter()
                if _local(e.tag) == "ext" and e.get("uri", "").startswith("{02D57815")
            ):
                out.append(
                    f"{head}\tchart-ext\t{ext.get('uri')}\t"
                    + re.sub(r"\s+", " ", ET.tostring(ext, encoding="unicode"))[:600]
                )
        out += [f"part\t{n}" for n in sorted(z.namelist())]
    return out


def workbooks() -> list[Any]:
    """The Windows job's workbooks."""
    steps = {
        case: [{
            "op": "press_keys", "sheet": "Data", "select": cells,
            "keys": [{"key": "alt"}, "N", *KINDS[kind][0], {"wait": 1}, {"key": "enter"},
                     {"wait": 1}],
        }]
        for case, (cells, kind) in CASES.items()
    }  # fmt: skip
    return drawing_books.workbooks(steps, lambda _: BOOK.name)


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = f"{SUITE}: Insert > Chart's data rule over ranges of different shapes"
    return drawing_books.write(job_id, out, purpose, workbooks(), [BOOK])


def windows_read(job: Path, result: Path) -> Path:
    """The Windows job's result, recorded."""
    return drawing_books.read(SUITE, COLUMNS, list(CASES), rows, job, result)


def mac() -> Path:
    """The Mac capture."""

    def change(case: str) -> None:
        cells, kind = CASES[case]
        drawing_books.tell(
            f'select range "{cells}" of worksheet "Data" of active workbook\ndelay 1'
        )
        chart_template._run(
            'tell application "System Events" to tell process "Microsoft Excel"\n'
            f'click menu item "{KINDS[kind][1]}" of {chart_template._CHART}\nend tell\ndelay 2'
        )
        if not chart_template._charts():  # a gallery: its first item
            chart_template._run('tell application "System Events" to key code 36\ndelay 2')

    return drawing_books.mac(
        SUITE, COLUMNS, list(CASES), lambda _: BOOK.read_bytes(), change, rows,
        f"a range of {BOOK.name} selected and a chart inserted by the menu bar's Insert > Chart",
    )  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
