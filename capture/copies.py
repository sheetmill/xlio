"""What Excel writes when cells holding a table, notes, a threaded comment or drawings are copied.

    uv run python -m capture.copies write JOB_ID OUT_DIR     # the Windows job's folder
    uv run python -m capture.copies read JOB_DIR RESULT_DIR  # windows/copies.tsv
    uv run python -m capture.copies mac                      # copies.tsv

The base (XlsxWriter's, then ``xlio.edit`` for the notes and the thread): sheet ``Data`` holds
the table ``Sales`` (A1:C6: ``Name``, ``Qty``, ``Double``, a calculated column
``Sales[[#This Row],[Qty]]*2`` with a number format, a totals row adding ``Qty``), a note on E2
(author ``Ann``), a threaded comment on E4 (author ``Bob``), a picture over E8:F10 and a text box
over H8:I10; sheet ``Other`` is empty. Each case copies one range to one destination, by two
routes: a person's keys (Windows: the job format's ``press_keys``, the range selected, Ctrl+C,
Go To by Ctrl+G, Ctrl+V; the Mac: the range and the destination selected through AppleScript,
Command+C and Command+V through System Events, Excel frontmost) and the object model (Windows:
the job format's ``copy_range``, ``Range.Copy`` with a destination; the Mac: AppleScript's ``copy
range`` with a destination), operations listed at
https://github.com/sheetmill/sheetmill/blob/3b92c772590905bd98f84481257353b149fd211a/docs/capture-jobs.md.
Recorded per case: every sheet's formulas, ``tableParts``, ``drawing`` and ``legacyDrawing``;
each table part whole; each sheet's comments, threaded comments, VML and drawing parts whole;
the persons part; the style records' ``dxfs`` and the count of ``cellXfs``; the defined names;
and the parts in the package.
"""

from __future__ import annotations

import datetime
import io
import posixpath
import re
import struct
import zipfile
import zlib
from pathlib import Path

from capture import apply_job, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _osascript, _quoted, _stopped

SUITE = "copies"
# copy -> (source range on Data, destination: a top-left cell, on Data unless the sheet is named)
COPIES: dict[str, tuple[str, str]] = {
    "table same": ("A1:C6", "A13"),
    "table other": ("A1:C6", "Other!B2"),
    "table part": ("A2:C3", "A20"),
    "table twice": ("A1:C6", "A13"),  # copied twice: the second paste beside the first
    "notes same": ("E1:E5", "K1"),
    "notes other": ("E1:E5", "Other!B2"),
    "drawings same": ("E7:I11", "E20"),
    "drawings other": ("E7:I11", "Other!B2"),
    "drawing part": ("E8:E9", "E30"),
    "everything": ("A1:I11", "Other!A1"),
}
ROUTES = ("keys", "object")
CASES = [f"{name} by {route}" for name in COPIES for route in ROUTES]
TWICE_AT = "E13"


def _png() -> bytes:
    """A 4 x 4 red PNG."""

    def chunk(kind: bytes, data: bytes) -> bytes:
        body = kind + data
        return struct.pack(">I", len(data)) + body + struct.pack(">I", zlib.crc32(body))

    rows = b"".join(b"\x00" + b"\xff\x00\x00" * 4 for _ in range(4))
    return (b"\x89PNG\r\n\x1a\n" + chunk(b"IHDR", struct.pack(">IIBBBBB", 4, 4, 8, 2, 0, 0, 0))
            + chunk(b"IDAT", zlib.compress(rows)) + chunk(b"IEND", b""))  # fmt: skip


def _book(path: Path) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    plain = path.with_name(path.stem + "_plain.xlsx")
    wb = xlsxwriter.Workbook(str(plain))
    ws = wb.add_worksheet("Data")
    wb.add_worksheet("Other")
    data = [["a", 1], ["b", 2], ["c", 3], ["d", 4]]
    fmt = wb.add_format({"num_format": "0.00"})
    ws.add_table("A1:C6", {
        "name": "Sales",
        "data": data,
        "total_row": True,
        "columns": [
            {"header": "Name", "total_string": "Total"},
            {"header": "Qty", "total_function": "sum"},
            {"header": "Double", "formula": "=Sales[[#This Row],[Qty]]*2", "format": fmt},
        ],
    })  # fmt: skip
    ws.write_string("E2", "noted")
    ws.write_string("E4", "threaded")
    ws.insert_image("E8", "red.png", {"image_data": io.BytesIO(_png()), "x_scale": 20,
                                      "y_scale": 10})  # fmt: skip
    ws.insert_textbox("H8", "box", {"width": 120, "height": 50})
    wb.close()

    import xlio.edit
    from xlio.edit import NoteBox

    with xlio.edit.open(plain) as package:
        sheet = package.sheet("Data")
        note = NoteBox((5, 15, 0, 10, 7, 31, 4, 9), 300.0, 10.0, 108, 59.25)
        thread = NoteBox((5, 15, 2, 10, 7, 31, 6, 9), 300.0, 40.0, 108, 59.25)
        sheet.set_note(2, 5, "a note", author="Ann", box=note)
        sheet.add_comment(4, 5, "a thread", author="Bob", box=thread)
        package.save(path)
    plain.unlink()


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    path = folder / "copies_base.xlsx"
    _book(path)
    return dict.fromkeys(CASES, path)


def _split(case: str) -> tuple[str, str, str, str]:
    """(copy, route, source on Data, destination with its sheet)."""
    name, _, route = case.rpartition(" by ")
    source, dest = COPIES[name]
    if "!" not in dest:
        dest = f"Data!{dest}"
    return name, route, source, dest


def _sheets(z: zipfile.ZipFile) -> list[tuple[str, str]]:
    """(name, part) of each sheet, in order."""
    book = z.read("xl/workbook.xml").decode()
    rels = z.read("xl/_rels/workbook.xml.rels").decode()
    out = []
    for m in re.finditer(r"<sheet\b[^>]*>", book):
        name = re.search(r'name="([^"]*)"', m[0])
        rid = re.search(r'r:id="([^"]*)"', m[0])
        if name and rid:
            target = _target(rels, rid[1])
            out.append((name[1], posixpath.normpath(posixpath.join("xl", target))))
    return out


def _target(rels: str, rid: str) -> str:
    for m in re.finditer(r"<Relationship\b[^>]*>", rels):
        if re.search(rf'Id="{re.escape(rid)}"', m[0]):
            t = re.search(r'Target="([^"]*)"', m[0])
            return t[1] if t else ""
    return ""


def records(data: bytes) -> list[list[str]]:
    """Each sheet's formulas and parts, the styles' dxfs, names, persons and the package's parts."""
    out: list[list[str]] = []
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        names = z.namelist()
        for sheet_name, part in _sheets(z):
            xml = z.read(part).decode()
            cell = r'<c r="([A-Z]+\d+)"[^>]*?>(?:(?!</c>).)*?<f\b[^>]*?(?:/>|>(.*?)</f>)'
            cells = re.findall(cell, xml, re.S)
            out.append([sheet_name, "formulas",
                        " | ".join(f"{r}={f}" for r, f in cells) or "none"])  # fmt: skip
            for name in ("tableParts", "drawing", "legacyDrawing"):
                m = re.search(rf"<{name}\b.*?</{name}>|<{name}\b[^>]*/>", xml, re.S)
                out.append([sheet_name, name, _one_line(m[0]) if m else "absent"])
            folder, base = posixpath.split(part)
            rels_name = f"{folder}/_rels/{base}.rels"
            rels = z.read(rels_name).decode() if rels_name in names else ""
            for m in re.finditer(r"<Relationship\b[^>]*>", rels):
                kind = re.search(r'Type="[^"]*/([^"/]*)"', m[0])
                target = re.search(r'Target="([^"]*)"', m[0])
                if not (kind and target):
                    continue
                child = posixpath.normpath(posixpath.join(folder, target[1]))
                if child in names and kind[1] in ("table", "comments", "threadedComment",
                                                  "vmlDrawing", "drawing"):  # fmt: skip
                    text = z.read(child).decode("utf-8", "replace")
                    out.append([sheet_name, f"{kind[1]} {child}", _one_line(text)])
                    if kind[1] == "drawing":
                        d_folder, d_base = posixpath.split(child)
                        d_rels = f"{d_folder}/_rels/{d_base}.rels"
                        if d_rels in names:
                            out.append([sheet_name, f"drawing rels {child}",
                                        _one_line(z.read(d_rels).decode())])  # fmt: skip
        persons = next((n for n in names if n.startswith("xl/persons/")), None)
        text = _one_line(z.read(persons).decode()) if persons else "absent"
        out.append(["book", "persons", text])
        book = z.read("xl/workbook.xml").decode()
        m = re.search(r"<definedNames>.*?</definedNames>", book, re.S)
        out.append(["book", "definedNames", _one_line(m[0]) if m else "absent"])
        styles = z.read("xl/styles.xml").decode()
        m = re.search(r"<dxfs\b.*?</dxfs>|<dxfs\b[^>]*/>", styles, re.S)
        out.append(["styles", "dxfs", _one_line(m[0]) if m else "absent"])
        m = re.search(r'<cellXfs count="(\d+)"', styles)
        out.append(["styles", "cellXfs count", m[1] if m else "0"])
    out.append(["package", "parts", " ".join(sorted(names))])
    return out


def _keys(source: str, dest: str) -> list[dict[str, object]]:
    return [{"op": "press_keys", "sheet": "Data", "select": f"Data!{source}", "keys": [
        {"chord": ["ctrl", "c"]}, {"wait": 1}, {"chord": ["ctrl", "g"]}, {"wait": 1}, dest,
        {"key": "enter"}, {"wait": 1}, {"chord": ["ctrl", "v"]}, {"wait": 2}, {"key": "escape"},
        {"wait": 1}]}]  # fmt: skip


def _steps() -> dict[str, list[dict[str, object]]]:
    out: dict[str, list[dict[str, object]]] = {}
    for case in CASES:
        name, route, source, dest = _split(case)
        dests = [dest, f"Data!{TWICE_AT}"] if name == "table twice" else [dest]
        steps: list[dict[str, object]] = []
        for d in dests:
            if route == "keys":
                steps += _keys(source, d)
            else:
                steps.append({"op": "copy_range", "range": f"Data!{source}", "destination": d})
        out[case] = steps
    return out


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (
        f"{SUITE}: open a workbook, copy a range holding a table, notes, a threaded "
        "comment or drawings by keys or by the object model, and save an .xlsx copy"
    )
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/copies.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of the base (built by",
              "  capture/copies.py), copies a range by keys (press_keys) or by the object model",
              "  (copy_range), and saves an .xlsx copy; accounts recorded as anonymous",
              "  (capture/identity.py)"]  # fmt: skip
    return apply_job.read(SUITE, "capture/copies.py", method, job, result, _steps(), records)


def _mac_copy(route: str, source: str, dest: str) -> str:
    """Copy ``source`` on Data to ``dest``; why the run must stop, or ``""``."""
    sheet, _, cell = dest.partition("!")
    if route == "object":
        done = _osascript('tell application "Microsoft Excel"\n'
                          f'copy range (range {_quoted(source)} of worksheet "Data" of active '
                          f"workbook) destination (range {_quoted(cell)} of worksheet "
                          f"{_quoted(sheet)} of active workbook)\nend tell")  # fmt: skip
        return _one_line(done.stderr) if done.returncode else ""
    steps = [
        (
            'tell application "Microsoft Excel"\nactivate\nactivate object worksheet "Data" of '
            f"active workbook\nselect range {_quoted(source)} of active sheet\nend tell\ndelay 0.5"
        ),
        'tell application "System Events" to keystroke "c" using {command down}\ndelay 1',
        (
            'tell application "Microsoft Excel"\nactivate\nactivate object worksheet '
            f"{_quoted(sheet)} of active workbook\nselect range {_quoted(cell)} of active sheet\n"
            "end tell\ndelay 0.5"
        ),
        'tell application "System Events" to keystroke "v" using {command down}\ndelay 2',
        'tell application "System Events" to key code 53\ndelay 1',  # Escape
    ]
    for script in steps:
        if why := _stopped():
            return why
        done = _osascript(script)
        if done.returncode:
            return _one_line(done.stderr)
    return ""


def mac() -> Path:
    """The Mac capture: ``tests/captures/copies.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built = bases(CONTAINER / "copies_bases")
    lines = []
    for k, case in enumerate(CASES):
        name, route, source, dest = _split(case)
        src, out = CONTAINER / f"xlio_copies_in{k}.xlsx", CONTAINER / f"xlio_copies_out{k}.xlsx"
        src.write_bytes(built[case].read_bytes())
        out.unlink(missing_ok=True)
        a, b = _quoted(src.name), _quoted(out.name)
        why = ""
        try:
            opened = _osascript('tell application "Microsoft Excel"\nset display alerts to false\n'
                                f"open workbook workbook file name {_quoted(str(src))}\n"
                                'activate object worksheet "Data" of active workbook\nactivate\n'
                                "end tell\ndelay 1")  # fmt: skip
            why = _one_line(opened.stderr) if opened.returncode else ""
            dests = [dest, f"Data!{TWICE_AT}"] if name == "table twice" else [dest]
            for d in dests:
                why = why or _mac_copy(route, source, d)
            if not why:
                saved = _osascript('tell application "Microsoft Excel" to save workbook as active '
                                   f"workbook filename {_quoted(str(out))} file format workbook "
                                   "normal file format")  # fmt: skip
                why = _one_line(saved.stderr) if saved.returncode else ""
            if why or not out.exists():
                lines.append("\t".join([case, "refused", "", (why or "no copy")[:300]]))
            else:
                lines += ["\t".join([case, *r]) for r in records(out.read_bytes())]
        finally:
            _osascript('tell application "Microsoft Excel"\n'
                       f"if exists workbook {a} then close workbook {a} saving no\n"
                       f"if exists workbook {b} then close workbook {b} saving no\n"
                       "set display alerts to true\nend tell")  # fmt: skip
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    head = [
        f"# suite: {SUITE} (capture/copies.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: the base built by capture/copies.py, a "
        "range copied by Command+C and Command+V (System Events, the range and the destination "
        "selected through AppleScript) or by AppleScript's copy range with a destination, and "
        "an .xlsx copy saved; accounts recorded as anonymous (capture/identity.py)",
        "\t".join(apply_job.COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac"),
    })  # fmt: skip
