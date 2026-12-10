"""``xlio.edit.Sheet.add_reply`` against Excel's Reply (capture ``reply_add``, Windows)."""

from __future__ import annotations

import contextlib
import io
import re
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")  # the capture modules build their bases with it

from capture import clear_ops, reply_add

import xlio.edit
from xlio.edit import NoteBox

CAPTURE = Path(__file__).parent / "captures" / "windows" / "reply_add.tsv"
BOX = NoteBox((1, 15, 0, 2, 3, 31, 4, 1), 59.25, 1.5, 108, 59.25)


def _excel() -> dict[str, dict[str, str]]:
    out: dict[str, dict[str, str]] = {}
    for line in CAPTURE.read_text(encoding="utf-8").splitlines():
        if line.startswith("#") or "\t" not in line:
            continue
        case, kind, index, xml = line.split("\t", 3)
        if kind == "part":
            out.setdefault(case, {})[index] = xml
    return out


def _shape(threads: str, comments: str) -> tuple[list[tuple[str, str, str]], list[str]]:
    """Each thread entry as (ref, the entry it replies to by order, text); the notes' texts."""
    ids: dict[str, str] = {}
    entries = []
    for m in re.finditer(r"<threadedComment\b([^>]*)><text>(.*?)</text>", threads):
        attrs = dict(re.findall(r'(\w+)="([^"]*)"', m[1]))
        ids[attrs["id"]] = str(len(ids))
        entries.append((attrs["ref"], ids.get(attrs.get("parentId", ""), "-"), m[2]))
    texts = re.findall(r"<t>(.*?)</t>", comments)
    return entries, texts


def _ours(case: str, tmp_path: Path) -> dict[str, str]:
    base, steps = reply_add.CASES[case]
    path = tmp_path / "base.xlsx"
    if base == "xlio":
        reply_add._xlio(path)
    else:
        clear_ops._plain(path)
    refs = {"A1": (1, 1), "B2": (2, 2)}
    out = io.BytesIO()
    stack = contextlib.ExitStack()
    package = stack.enter_context(xlio.edit.open(path))
    for step in steps:
        if step["op"] == "save_as":
            package.save(tmp_path / "stored.xlsx")
            stack.close()
            package = stack.enter_context(xlio.edit.open(tmp_path / "stored.xlsx"))
            continue
        if step["op"] == "reopen":
            continue
        row, column = refs[str(step["range"]).split("!")[1]]
        sheet = package.sheet("Data")
        if step["op"] == "add_threaded_comment":
            sheet.add_comment(row, column, str(step["text"]), author="Writer", box=BOX)
        else:
            sheet.add_reply(row, column, str(step["text"]), author="Writer")
    with stack:
        package.save_to(out)
    records = clear_ops.records(out.getvalue())
    return {r[1]: r[2] for r in records if r[0] == "part"}


@pytest.mark.parametrize("case", list(reply_add.CASES))
def test_replies_as_excel_writes_them(case, tmp_path):
    excel, ours = _excel()[case], _ours(case, tmp_path)
    assert _shape(ours["threadedComment"], ours["comments"]) == _shape(
        excel["threadedComment"], excel["comments"]
    )


def test_a_reply_needs_a_thread(tmp_path):
    path = tmp_path / "plain.xlsx"
    clear_ops._plain(path)
    with xlio.edit.open(path) as package:
        package.sheet("Data").add_reply(1, 1, "lost", author="Writer")
        with pytest.raises(ValueError, match="no threaded comment"):
            package.save_to(io.BytesIO())
