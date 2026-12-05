"""How Excel clears a range's hyperlinks, notes and threaded comments, and conditional formats.

    uv run python -m capture.clear_ops write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.clear_ops read JOB_DIR RESULT_DIR  # .../windows/clear_ops.tsv
    uv run python -m capture.clear_ops mac                      # tests/captures/clear_ops.tsv
    uv run python -m capture.clear_ops mac-threads SAVED_XLSX   # .../clear_threads.tsv

XlsxWriter builds three bases, each with one sheet ``Data``:

- ``links``: external hyperlinks in A1 and A2 (the same target), an internal one in A3
  (``location``), another external one in A4, and one over the range B1:C2 (its ``ref`` widened
  after XlsxWriter writes B1).
- ``notes``: notes in A1 and A2 by ``Ann``, in B3 by ``Bob``, and in C5 with its box moved and
  shown.
- ``formats``: conditional formats on A1:C3 (cell value), on E1:E5 (a data bar with its Excel
  2010 half in the extension list), on G1:G3 and I1:I3 (one rule over two areas), and on H1:H4.

Each case opens a copy of its base and clears a range, as Excel's Clear menu does: Clear
Hyperlinks, Clear Comments (notes and threaded comments) or Clear Formats; on Windows through the
job format's ``clear`` (``what``: ``hyperlinks``, ``notes``, ``formats``), with ``add_note``
and ``add_threaded_comment`` for the thread cases, on a workbook without comments
(:data:`WINDOWS_CASES`);
on the Mac through AppleScript's ``clear hyperlinks``, ``clear Excel comments`` and
``clear range formats`` (:data:`CASES`). Excel's AppleScript cannot add a threaded comment: the
Mac's thread cases (``mac-threads``) open the Windows case ``thread base`` as Excel for Windows
saved it, its person renamed ``Author``. Recorded per case: the sheet's ``hyperlinks``,
``legacyDrawing``, ``conditionalFormatting`` elements and ``extLst``; each cell of A1:I6 as
written; the comments, VML, threaded comments and persons parts whole; the sheet's
relationships; the content types; the style records' counts; the package's part names.
"""

from __future__ import annotations

import datetime
import io
import posixpath
import re
import subprocess
import zipfile
from collections.abc import Callable, Mapping
from pathlib import Path

from capture import apply_job, cli
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, HERE, TIME_LIMIT, excel_version

SUITE = "clear_ops"
COLUMNS = ["case", "kind", "index", "xml"]
REFS = [f"{c}{r}" for r in range(1, 7) for c in "ABCDEFGHI"]
WHAT = {"hyperlinks": "clear hyperlinks", "notes": "clear Excel comments",
        "formats": "clear range formats"}  # fmt: skip


def _links(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    ws.write_url("A1", "https://example.com/a")
    ws.write_url("A2", "https://example.com/a")
    ws.write_url("A3", "internal:Data!C1")
    ws.write_url("A4", "https://example.com/b")
    ws.write_url("B1", "https://example.com/c")
    wb.close()
    _rewrite(path, "xl/worksheets/sheet1.xml",
             lambda t: t.replace('<hyperlink ref="B1"', '<hyperlink ref="B1:C2"'))  # fmt: skip


def _notes(path: Path) -> None:
    import xlsxwriter

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    ws.write_comment("A1", "first", {"author": "Ann"})
    ws.write_comment("A2", "second", {"author": "Ann"})
    ws.write_comment("B3", "third", {"author": "Bob"})
    ws.write_comment("C5", "moved", {"author": "Ann", "x_offset": 40, "y_offset": 30,
                                     "visible": True})  # fmt: skip
    wb.close()


def _formats(path: Path) -> None:
    import xlsxwriter

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    red = wb.add_format({"bg_color": "#FFC7CE"})
    for r in range(6):
        ws.write_row(r, 0, [r + c for c in range(9)])
    ws.conditional_format("A1:C3", {"type": "cell", "criteria": ">", "value": 5, "format": red})
    ws.conditional_format("E1:E5", {"type": "data_bar", "data_bar_2010": True})
    ws.conditional_format("G1:G3", {"type": "cell", "criteria": "<", "value": 3, "format": red,
                                    "multi_range": "G1:G3 I1:I3"})  # fmt: skip
    ws.conditional_format("H1:H4", {"type": "cell", "criteria": "=", "value": 4, "format": red})
    wb.close()


def _plain(path: Path) -> None:
    import xlsxwriter

    wb = xlsxwriter.Workbook(str(path))
    wb.add_worksheet("Data").write_number(0, 0, 1)
    wb.close()


def _rewrite(path: Path, part: str, change: Callable[[str], str]) -> None:
    with zipfile.ZipFile(path) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in items:
            if info.filename == part:
                data = change(data.decode()).encode()
            z.writestr(info, data)


BUILT: dict[str, Callable[[Path], None]] = {
    "link": _links, "note": _notes, "cf": _formats, "thread": _plain,
}  # fmt: skip


def _w(range_: str, what: str) -> dict[str, object]:
    return {"op": "clear", "range": f"Data!{range_}", "what": what}


def _m(range_: str, what: str) -> str:
    return f'{WHAT[what]} range "{range_}" of active sheet'


# case -> (range, what) cleared; the base is named by the case's first word.
CLEARS: dict[str, tuple[str, str] | None] = {
    "link base": None,
    "link one": ("A1", "hyperlinks"),
    "link shared": ("A2", "hyperlinks"),
    "link internal": ("A3", "hyperlinks"),
    "link range part": ("B1", "hyperlinks"),
    "link range whole": ("B1:C2", "hyperlinks"),
    "link all": ("A1:C4", "hyperlinks"),
    "note base": None,
    "note one": ("A1", "notes"),
    "note author": ("B3", "notes"),
    "note moved": ("C5", "notes"),
    "note all": ("A1:C5", "notes"),
    "cf base": None,
    "cf whole": ("A1:C3", "formats"),
    "cf corner": ("A1", "formats"),
    "cf edge": ("A1:C1", "formats"),
    "cf middle": ("B2", "formats"),
    "cf column": ("B1:B3", "formats"),
    "cf two areas": ("G2:I2", "formats"),
    "cf one block": ("H1:H4", "formats"),
    "cf bar part": ("E2", "formats"),
    "cf bar whole": ("E1:E5", "formats"),
    "cf all": ("A1:I6", "formats"),
}
THREADS: dict[str, list[dict[str, object]]] = {
    "thread base": [],
    "thread one": [_w("A1", "notes")],
    "thread all": [_w("A1:B2", "notes")],
    "thread beside note": [_w("A1", "notes")],
}
_ADDED: list[dict[str, object]] = [
    {"op": "add_threaded_comment", "range": "Data!A1", "text": "first thread"},
    {"op": "add_threaded_comment", "range": "Data!B2", "text": "second thread"},
]

WINDOWS_CASES: dict[str, list[dict[str, object]]] = {
    **{case: [] if c is None else [_w(*c)] for case, c in CLEARS.items()},
    **{case: [*_ADDED,
              *([{"op": "add_note", "range": "Data!A3", "text": "a note"}]
                if case == "thread beside note" else []),
              *steps] for case, steps in THREADS.items()},
}  # fmt: skip
CASES: dict[str, list[str]] = {case: [] if c is None else [_m(*c)] for case, c in CLEARS.items()}
MAC_THREADS: dict[str, list[str]] = {
    "thread base": [],
    "thread one": [_m("A1", "notes")],
    "thread all": [_m("A1:B2", "notes")],
}


def bases(folder: Path) -> dict[str, Path]:
    """Each case's base, built in ``folder``."""
    built: dict[str, Path] = {}
    for kind, make in BUILT.items():
        built[kind] = folder / f"clear_ops_{kind}.xlsx"
        make(built[kind])
    return {case: built[case.split()[0]] for case in WINDOWS_CASES}


def _one_line(text: str) -> str:
    return text.replace("\r", "\\r").replace("\n", "\\n").replace("\t", "\\t")


def _element(name: str, text: str) -> list[str]:
    found = re.findall(rf"<{name}\b[^>]*?/>|<{name}\b.*?</{name}>", text, re.S)
    return [_one_line(m) for m in found] or ["absent"]


def records(data: bytes) -> list[list[str]]:
    """(kind, index, xml) of a saved workbook's cleared features."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = z.namelist()
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        rels_name = "xl/worksheets/_rels/sheet1.xml.rels"
        rels = z.read(rels_name).decode() if rels_name in names else ""
        out = []
        for name in ("hyperlinks", "legacyDrawing", "conditionalFormatting", "extLst"):
            out += [["sheet", f"{name} {k}", x] for k, x in enumerate(_element(name, sheet))]
        for ref in REFS:
            m = re.search(rf'<c r="{ref}"[^>]*?/>|<c r="{ref}"[^>]*?>.*?</c>', sheet, re.S)
            out.append(["cell", ref, m[0] if m else "absent"])
        targets = dict(re.findall(r'Type="[^"]*/([^"/]*)"[^>]*?Target="([^"]*)"', rels))
        for kind in ("comments", "vmlDrawing", "threadedComment"):
            target = targets.get(kind)
            part = posixpath.normpath(posixpath.join("xl/worksheets", target)) if target else ""
            text = z.read(part).decode("utf-8", "replace") if part in names else "absent"
            out.append(["part", kind, _one_line(text)])
        persons = next((n for n in names if n.startswith("xl/persons/")), None)
        out.append(
            ["part", "persons", _one_line(z.read(persons).decode()) if persons else "absent"]
        )
        styles = z.read("xl/styles.xml").decode()
        for name in ("dxfs", "cellXfs"):
            m = re.search(rf'<{name} count="(\d+)"', styles)
            out.append(["count", name, m[1] if m else "0"])
        out.append(["rels", "", _one_line(rels) or "absent"])
        out.append(["types", "", _one_line(z.read("[Content_Types].xml").decode())])
    out.append(["parts", "", " ".join(sorted(names))])
    return out


def anonymous(rows: list[list[str]]) -> list[list[str]]:
    """``rows`` with the account Excel wrote as the comments' author made ``Author``.

    Excel names the person who adds a note or a threaded comment: its persons part's
    ``displayName``, ``userId`` and ``providerId``, and a note's author. Those are the
    capturing machine's account, not Excel's behavior: a note author other than the bases' own
    (``Ann``, ``Bob``) or a threaded comment's placeholder (``tc=...``) becomes ``Author``, and
    the persons part reads as :func:`threads_base` writes it.
    """

    def author(m: re.Match[str]) -> str:
        keep = m[1] in ("Ann", "Bob") or m[1].startswith("tc=")
        return m[0] if keep else "<author>Author</author>"

    out = []
    for kind, index, xml in rows:
        if kind == "part" and index == "comments":
            xml = re.sub(r"<author>(.*?)</author>", author, xml)
        if kind == "part" and index == "persons":
            xml = re.sub(r'displayName="[^"]*"', 'displayName="Author"', xml)
            xml = re.sub(r'userId="[^"]*"', 'userId="Author"', xml)
            xml = re.sub(r'providerId="[^"]*"', 'providerId="None"', xml)
        out.append([kind, index, xml])
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = ("clear_ops: open a workbook, add notes or threaded comments where a case "
               "says, clear a range's hyperlinks, comments or formats and save an .xlsx "
               "copy")  # fmt: skip
    out.mkdir(parents=True, exist_ok=True)
    return apply_job.write(job_id, out, purpose, WINDOWS_CASES, bases(out))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/clear_ops.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of each case's base (built by",
              "  capture/clear_ops.py), adds threaded comments or a note where the case says,",
              "  clears a range through the Clear menu's commands and saves an .xlsx",
              "  copy; the account named as the comments' author is recorded as Author",
              "  (anonymous in capture/clear_ops.py)"]  # fmt: skip
    return apply_job.read(SUITE, "capture/clear_ops.py", method, job, result, WINDOWS_CASES,
                          lambda data: anonymous(records(data)))  # fmt: skip


def _run(cases: Mapping[str, list[str]], built: Mapping[str, Path], tag: str) -> list[str]:
    lines = []
    for k, (case, statements) in enumerate(cases.items()):
        src, out = CONTAINER / f"xlio_{tag}_in{k}.xlsx", CONTAINER / f"xlio_{tag}_out{k}.xlsx"
        src.write_bytes(built[case].read_bytes())
        out.unlink(missing_ok=True)
        try:
            run = subprocess.run(
                ["osascript", str(HERE / "style_apply.applescript"), str(src), str(out),
                 *statements],
                capture_output=True, text=True, check=False, timeout=int(TIME_LIMIT),
            )  # fmt: skip
            if run.returncode != 0 or not out.exists():
                said = re.search(r"error: (.*)", run.stderr)
                error = _one_line(said[1] if said else run.stderr)[:200]
                lines.append("\t".join([case, "refused", "", error]))
            else:
                lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
        finally:
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    return lines


def _write_mac(suite: str, action: str, base_note: str, lines: list[str], version: str) -> Path:
    head = [
        f"# suite: {suite} (capture/clear_ops.py {action}); Excel {version} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: {base_note}, the case's range cleared "
        "through AppleScript (style_apply.applescript) and the workbook saved; read as "
        "capture/clear_ops.py reads its saves",
        "\t".join(COLUMNS),
    ]
    path = CAPTURES / f"{suite}.tsv"
    write_capture(path, head + lines)
    return path


def mac() -> Path:
    """The Mac capture: ``tests/captures/clear_ops.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built = bases(CONTAINER)
    try:
        lines = _run(CASES, built, "clear")
    finally:
        for path in set(built.values()):
            path.unlink(missing_ok=True)
    return _write_mac(SUITE, "mac", "each case's base built by capture/clear_ops.py", lines,
                      version)  # fmt: skip


def threads_base(saved: Path, out: Path) -> Path:
    """The Windows case ``thread base`` as saved, its person named ``Author``, as ``out``."""
    with zipfile.ZipFile(saved) as z:
        items = [(i, z.read(i.filename)) for i in z.infolist()]
    with zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as z:
        for info, data in items:
            if info.filename.startswith("xl/persons/"):
                text = re.sub(r'displayName="[^"]*"', 'displayName="Author"', data.decode())
                text = re.sub(r'userId="[^"]*"', 'userId="Author"', text)
                data = re.sub(r'providerId="[^"]*"', 'providerId="None"', text).encode()
            z.writestr(info, data)
    return out


def mac_threads(saved: Path) -> Path:
    """The Mac's thread cases: ``tests/captures/clear_threads.tsv``."""
    refuse_open_workbooks()
    version = excel_version()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    base = threads_base(Path(saved), CONTAINER / "clear_threads_base.xlsx")
    try:
        lines = _run(MAC_THREADS, dict.fromkeys(MAC_THREADS, base), "threads")
    finally:
        base.unlink(missing_ok=True)
    return _write_mac("clear_threads", "mac-threads", "the Windows case thread base as Excel "
                      "for Windows saved it, its person named Author", lines, version)  # fmt: skip


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
        "mac-threads": (mac_threads, ["saved:path"], "the thread cases in Excel for Mac"),
    })  # fmt: skip
