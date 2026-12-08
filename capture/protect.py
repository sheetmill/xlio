"""What Excel writes when it protects a sheet or a workbook, and which password hashes it takes.

    uv run python -m capture.protect write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.protect read JOB_DIR RESULT_DIR  # .../windows/protect.tsv
    uv run python -m capture.protect mac                      # tests/captures/protect.tsv

Each case's base (XlsxWriter's, sheet ``Data``, numbers in A1:C3) is plain, or its sheet is
protected already with the password ``secret``: by XlsxWriter, in the legacy 16-bit form
(``legacy``), or in the iterated SHA-512 form computed here from a fixed salt and 100,000 spins
(``sha512``). Cases (:data:`CASES`): Review > Protect Sheet by keys with the dialog's defaults, with
no password and with ``secret`` (Windows only: Alt R P S, the password typed and confirmed);
the object model's protection of the sheet (``Worksheet.Protect``, the job format's ``protect``,
an operation of the format's version after the one ``capture/apply_job.py`` cites; the Mac's
``protect worksheet``), without and with ``secret``, and with formatting cells, inserting rows,
deleting columns, sorting, filtering and pivot tables allowed (the Mac: the first three, its
AppleScript having no term for the others); the workbook's structure protected
with ``secret``; and each protected base unprotected with ``secret`` (refused if Excel does not
take the stored hash). Recorded per case: the sheet's ``sheetProtection`` and the workbook's
``workbookProtection``, whole.
"""

from __future__ import annotations

import base64
import datetime
import hashlib
import io
import re
import zipfile
from pathlib import Path

from capture import apply_job, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _osascript, _quoted

SUITE = "protect"
PASSWORD = "secret"
SALT = bytes(range(16))
ALLOW = ["formatting_cells", "inserting_rows", "deleting_columns", "sorting", "filtering",
         "using_pivot_tables"]  # fmt: skip
# Excel's AppleScript has no terms for allowing sorting, filtering or pivot tables.
_MAC_ALLOW = {name: "allow " + name.replace("_", " ") for name in ALLOW[:3]}


def _keys(password: str | None) -> list[object]:
    keys: list[object] = [{"key": "alt"}, {"wait": 1}, "r", {"wait": 1}, "p", {"wait": 1}, "s",
                          {"wait": 2}]  # fmt: skip
    if password:
        keys += [password, {"key": "enter"}, {"wait": 2}, password, {"key": "enter"}, {"wait": 2}]
    else:
        keys += [{"key": "enter"}, {"wait": 2}]
    return keys


def _protect(**extra: object) -> dict[str, object]:
    return {"op": "protect", "sheet": "Data", **extra}


# case -> (base, Windows steps or None, Mac AppleScript or None)
CASES: dict[str, tuple[str, list[dict[str, object]] | None, str | None]] = {
    "ui default": ("plain", [{"op": "press_keys", "sheet": "Data", "keys": _keys(None)}], None),
    "ui password": ("plain", [{"op": "press_keys", "sheet": "Data", "keys": _keys(PASSWORD)}],
                    None),
    "om default": ("plain", [_protect()], "protect worksheet s"),
    "om password": ("plain", [_protect(password=PASSWORD)],
                    f'protect worksheet s password "{PASSWORD}"'),
    "om allow": ("plain", [_protect(password=PASSWORD, **{f"allow_{a}": True for a in ALLOW})],
                 f'protect worksheet s password "{PASSWORD}" '
                 + " ".join(f"{v} true" for v in _MAC_ALLOW.values())),
    "workbook": ("plain", [{"op": "protect", "workbook": True, "password": PASSWORD,
                            "structure": True}],
                 f'protect workbook active workbook password "{PASSWORD}" structure true'),
    "unprotect legacy": ("legacy", [{"op": "unprotect", "sheet": "Data", "password": PASSWORD}],
                         f'unprotect s password "{PASSWORD}"'),
    "unprotect sha512": ("sha512", [{"op": "unprotect", "sheet": "Data", "password": PASSWORD}],
                         f'unprotect s password "{PASSWORD}"'),
}  # fmt: skip


def sha512(password: str, salt: bytes, spins: int) -> str:
    """The iterated hash, base64, as ``hashValue`` holds it ([MS-OFFCRYPTO] 2.3.7.4)."""
    digest = hashlib.sha512(salt + password.encode("utf-16-le")).digest()
    for k in range(spins):
        digest = hashlib.sha512(digest + k.to_bytes(4, "little")).digest()
    return base64.b64encode(digest).decode()


def _book(path: Path, base: str) -> None:
    import xlsxwriter  # type: ignore[import-untyped]

    wb = xlsxwriter.Workbook(str(path))
    ws = wb.add_worksheet("Data")
    for r in range(3):
        ws.write_row(r, 0, [r * 3 + c for c in range(3)])
    if base != "plain":
        ws.protect(PASSWORD)
    wb.close()
    if base == "sha512":
        element = ('<sheetProtection algorithmName="SHA-512" '
                   f'hashValue="{sha512(PASSWORD, SALT, 100000)}" '
                   f'saltValue="{base64.b64encode(SALT).decode()}" spinCount="100000" '
                   'sheet="1" objects="1" scenarios="1"/>')  # fmt: skip
        with zipfile.ZipFile(path) as z:
            items = [(i, z.read(i)) for i in z.infolist()]
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            for info, data in items:
                if info.filename == "xl/worksheets/sheet1.xml":
                    data = re.sub(rb"<sheetProtection\b[^>]*/>", element.encode(), data)
                z.writestr(info, data)


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    built = {}
    for base in ("plain", "legacy", "sha512"):
        built[base] = folder / f"protect_{base}.xlsx"
        _book(built[base], base)
    return {case: built[base] for case, (base, _, _) in CASES.items()}


def records(data: bytes) -> list[list[str]]:
    """The sheet's ``sheetProtection`` and the workbook's ``workbookProtection``."""
    with zipfile.ZipFile(io.BytesIO(data)) as z:
        sheet = z.read("xl/worksheets/sheet1.xml").decode()
        book = z.read("xl/workbook.xml").decode()
    out = []
    for where, text, name in (("sheet", sheet, "sheetProtection"),
                              ("book", book, "workbookProtection")):  # fmt: skip
        m = re.search(rf"<{name}\b[^>]*/>", text)
        out.append([where, name, _one_line(m[0]) if m else "absent"])
    return out


def _windows() -> dict[str, list[dict[str, object]]]:
    return {case: steps for case, (_, steps, _) in CASES.items() if steps is not None}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (f"{SUITE}: open a workbook, protect its sheet (Review > Protect Sheet by keys, "
               "or the object model) or its structure, or unprotect it, and save an .xlsx "
               "copy")  # fmt: skip
    built = bases(out / f"{job_id}.bases")
    cases = _windows()
    return apply_job.write(job_id, out, purpose, cases, {c: built[c] for c in cases})


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/protect.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of each case's base (built by",
              "  capture/protect.py), protects or unprotects it (keys or the object model) and",
              "  saves an .xlsx copy"]  # fmt: skip
    return apply_job.read(SUITE, "capture/protect.py", method, job, result, _windows(), records)


def mac() -> Path:
    """The Mac capture: ``tests/captures/protect.tsv``."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built = bases(CONTAINER / "protect_bases")
    lines = []
    cases = {c: m for c, (_, _, m) in CASES.items() if m is not None}
    for k, (case, statement) in enumerate(cases.items()):
        src, out = CONTAINER / f"xlio_protect_in{k}.xlsx", CONTAINER / f"xlio_protect_out{k}.xlsx"
        src.write_bytes(built[case].read_bytes())
        out.unlink(missing_ok=True)
        a, b = _quoted(src.name), _quoted(out.name)
        try:
            scripts = [
                'tell application "Microsoft Excel"\nset display alerts to false\n'
                f"open workbook workbook file name {_quoted(str(src))}\nend tell\ndelay 1",
                'tell application "Microsoft Excel"\nset s to worksheet "Data" of active '
                f"workbook\n{statement}\nend tell",
                'tell application "Microsoft Excel" to save workbook as active workbook '
                f"filename {_quoted(str(out))} file format workbook normal file format",
            ]
            why = ""
            for script in scripts:
                done = _osascript(script)
                if done.returncode:
                    why = _one_line(done.stderr)
                    break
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
        f"# suite: {SUITE} (capture/protect.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: each case's base built by "
        "capture/protect.py, protected or unprotected through AppleScript (protect worksheet, "
        "protect workbook, unprotect), and an .xlsx copy saved",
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
