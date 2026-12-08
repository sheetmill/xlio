"""What Excel writes when a reply is added to a threaded comment.

    uv run python -m capture.reply_add write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.reply_add read JOB_DIR RESULT_DIR  # .../windows/reply_add.tsv
    uv run python -m capture.reply_add mac                      # tests/captures/reply_add.tsv

On Windows through the job format's ``add_threaded_comment`` and ``add_reply``
(``CommentThreaded.AddReply``) and ``reopen`` (a copy saved and opened again, so that the reply
goes to a stored thread), operations of the format's version after the one ``capture/apply_job.py``
cites, on a plain
workbook (sheet ``Data``, 1 in A1) or on one holding a thread xlio wrote (``xlio.edit``'s
``add_comment``, ``xlio thread``). Cases: one reply; two replies; a reply to a stored thread;
a reply to the thread on A1 beside a later one on B2; a reply to xlio's thread. Recorded per case
what ``capture/clear_ops.py`` records (the sheet's cells and legacy drawing, the notes, VML,
threaded comments and persons parts whole), with every account anonymous.

On the Mac, whose AppleScript adds no thread or reply, a person's keys on the ``xlio thread``
case: A1 selected through AppleScript, Command+Shift+M (New Comment, which on a cell holding a
thread opens its reply box), the text typed and Command+Return to post it, through System
Events with Excel frontmost; then a copy saved.
"""

from __future__ import annotations

import datetime
from pathlib import Path

from capture import apply_job, clear_ops, cli
from capture.clear_ops import _one_line
from capture.edition import edition_line
from capture.excel import refuse_open_workbooks
from capture.paths import write_capture
from capture.probe import CAPTURES, CONTAINER, excel_version
from capture.text_entry import _osascript, _quoted, _stopped

SUITE = "reply_add"


def _thread(cell: str, text: str) -> dict[str, object]:
    return {"op": "add_threaded_comment", "range": f"Data!{cell}", "text": text}


def _reply(cell: str, text: str) -> dict[str, object]:
    return {"op": "add_reply", "range": f"Data!{cell}", "text": text}


_STORED = [{"op": "save_as", "name": "stored.xlsx", "format": "xlsx"},
           {"op": "reopen", "name": "stored.xlsx"}]  # fmt: skip
# case -> (base, steps)
CASES: dict[str, tuple[str, list[dict[str, object]]]] = {
    "one reply": ("plain", [_thread("A1", "first"), _reply("A1", "second")]),
    "two replies": ("plain", [_thread("A1", "first"), _reply("A1", "second"),
                              _reply("A1", "third")]),
    "stored": ("plain", [_thread("A1", "first"), *_STORED, _reply("A1", "second")]),
    "beside": ("plain", [_thread("A1", "first"), _thread("B2", "other"),
                         _reply("A1", "second")]),
    "xlio thread": ("xlio", [_reply("A1", "second")]),
}  # fmt: skip


def _xlio(path: Path) -> None:
    """A plain workbook with a thread on A1 written by ``xlio.edit`` (author ``Writer``)."""
    import xlio.edit
    from xlio.edit import NoteBox

    plain = path.with_name(path.stem + "_plain.xlsx")
    clear_ops._plain(plain)
    with xlio.edit.open(plain) as package:
        package.sheet("Data").add_comment(
            1,
            1,
            "first",
            author="Writer",
            box=NoteBox((1, 15, 0, 2, 3, 31, 4, 1), 59.25, 1.5, 108, 59.25),
        )
        package.save(path)
    plain.unlink()


def bases(folder: Path) -> dict[str, Path]:
    folder.mkdir(parents=True, exist_ok=True)
    built = {"plain": folder / "reply_plain.xlsx", "xlio": folder / "reply_xlio.xlsx"}
    clear_ops._plain(built["plain"])
    _xlio(built["xlio"])
    return {case: built[base] for case, (base, _) in CASES.items()}


def _steps() -> dict[str, list[dict[str, object]]]:
    return {case: steps for case, (_, steps) in CASES.items()}


def windows_write(job_id: str, out: Path) -> Path:
    """The Windows job's folder."""
    purpose = (f"{SUITE}: open a workbook, add threaded comments and replies to them (or a reply "
               "to a thread it holds), and save an .xlsx copy")  # fmt: skip
    return apply_job.write(job_id, out, purpose, _steps(), bases(out / f"{job_id}.bases"))


def windows_read(job: Path, result: Path) -> Path:
    """``tests/captures/windows/reply_add.tsv`` and its job."""
    method = ["method: the job beside this file opens a copy of each case's base (built by",
              "  capture/reply_add.py), adds threaded comments and replies by the object model",
              "  and saves an .xlsx copy; accounts recorded as anonymous",
              "  (capture/identity.py)"]  # fmt: skip
    return apply_job.read(SUITE, "capture/reply_add.py", method, job, result, _steps(),
                          clear_ops.records)  # fmt: skip


MAC_CASES = {"xlio thread": "second"}


def mac() -> Path:
    """The Mac capture: ``tests/captures/reply_add.tsv`` (keys)."""
    refuse_open_workbooks()
    CONTAINER.mkdir(parents=True, exist_ok=True)
    built = bases(CONTAINER / "reply_bases")
    lines = []
    for k, (case, text) in enumerate(MAC_CASES.items()):
        src, out = CONTAINER / f"xlio_reply_in{k}.xlsx", CONTAINER / f"xlio_reply_out{k}.xlsx"
        src.write_bytes(built[case].read_bytes())
        out.unlink(missing_ok=True)
        a, b = _quoted(src.name), _quoted(out.name)
        why = ""
        try:
            steps = [
                'tell application "Microsoft Excel"\nset display alerts to false\n'
                f"open workbook workbook file name {_quoted(str(src))}\n"
                'activate object worksheet "Data" of active workbook\nactivate\n'
                'select range "A1" of active sheet\nend tell\ndelay 1',
                'tell application "Microsoft Excel"\nactivate\nselect range "A1" of active sheet\n'
                "end tell\ndelay 2",
                'tell application "System Events" to keystroke "m" using {command down, '
                "shift down}\ndelay 2",
                f'tell application "System Events" to keystroke {_quoted(text)}\ndelay 1',
                'tell application "System Events" to keystroke return using {command down}\n'
                "delay 2",
                'tell application "System Events" to key code 53\ndelay 1',  # Escape
            ]
            for n, script in enumerate(steps):
                if n > 1 and (why := _stopped()):  # keys only with Excel frontmost
                    break
                done = _osascript(script)
                if done.returncode:
                    why = _one_line(done.stderr)
                    break
            if not why:
                saved = _osascript('tell application "Microsoft Excel" to save workbook as active '
                                   f"workbook filename {_quoted(str(out))} file format workbook "
                                   "normal file format")  # fmt: skip
                why = _one_line(saved.stderr) if saved.returncode else ""
            if why or not out.exists():
                lines.append("\t".join([case, "refused", "", (why or "no copy")[:300]]))
            else:
                lines += ["\t".join([case, *r]) for r in clear_ops.records(out.read_bytes())]
        finally:
            _osascript('tell application "Microsoft Excel"\n'
                       f"if exists workbook {a} then close workbook {a} saving no\n"
                       f"if exists workbook {b} then close workbook {b} saving no\n"
                       "set display alerts to true\nend tell")  # fmt: skip
            src.unlink(missing_ok=True)
            out.unlink(missing_ok=True)
        print(case, flush=True)
    head = [
        f"# suite: {SUITE} (capture/reply_add.py mac); Excel {excel_version()} for Mac, en_US",
        edition_line(),
        f"# captured: {datetime.date.today()}; method: the base built by capture/reply_add.py, A1 "
        "selected through AppleScript, Command+Shift+M, the reply typed and Command+Return "
        "(System Events), and an .xlsx copy saved; accounts recorded as anonymous "
        "(capture/identity.py)",
        "\t".join(apply_job.COLUMNS),
    ]
    path = CAPTURES / f"{SUITE}.tsv"
    write_capture(path, head + lines)
    return path


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
        "mac": (mac, [], "run the capture in Excel for Mac, by keys"),
    })  # fmt: skip
