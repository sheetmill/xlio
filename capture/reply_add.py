"""What Excel writes when a reply is added to a threaded comment.

    uv run python -m capture.reply_add write JOB_ID OUT_DIR     # the job folder, for Windows
    uv run python -m capture.reply_add read JOB_DIR RESULT_DIR  # .../windows/reply_add.tsv

On Windows through the job format's ``add_threaded_comment`` and ``add_reply``
(``CommentThreaded.AddReply``) and ``reopen`` (a copy saved and opened again, so that the reply
goes to a stored thread), operations of the format's version after the one ``capture/apply_job.py``
cites, on a plain
workbook (sheet ``Data``, 1 in A1) or on one holding a thread xlio wrote (``xlio.edit``'s
``add_comment``, ``xlio thread``). Cases: one reply; two replies; a reply to a stored thread;
a reply to the thread on A1 beside a later one on B2; a reply to xlio's thread. Recorded per case
what ``capture/clear_ops.py`` records (the sheet's cells and legacy drawing, the notes, VML,
threaded comments and persons parts whole), with every account anonymous.
"""

from __future__ import annotations

from pathlib import Path

from capture import apply_job, clear_ops, cli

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


if __name__ == "__main__":
    cli.main(__doc__, {
        "write": (windows_write, ["job_id", "out:path"], "write the Windows job's folder"),
        "read": (windows_read, ["job:path", "result:path"], "read the Windows job's result"),
    })  # fmt: skip
