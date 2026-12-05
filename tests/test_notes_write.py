"""Notes and threaded comments added through ``xlio.edit.Sheet.set_note`` and ``add_comment``.

Capture ``add_parts`` holds what Excel wrote for notes its scripting added (both platforms: one
note, two in reverse cell order, one beside notes a workbook has) and for threaded comments
(Windows: one, two in reverse order). Given each box as Excel placed it (the caller measures it),
the writer's parts equal Excel's but for the random ids and the time.
"""

from __future__ import annotations

import datetime
import re
import zipfile
from pathlib import Path

import pytest

pytest.importorskip("xlsxwriter")
from capture import add_parts, clear_ops

import xlio
import xlio.edit
from xlio._notes_write import NoteStep
from xlio.edit import NoteBox

CAPTURES = Path(__file__).parent / "captures"
PLATFORMS = {"mac": CAPTURES / "add_parts.tsv", "windows": CAPTURES / "windows" / "add_parts.tsv"}
GUID = re.compile(r"\{[0-9A-F]{8}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{4}-[0-9A-F]{12}\}")


def _records(platform: str, case: str) -> dict[tuple[str, str], str]:
    rows = [line.split("\t") for line in PLATFORMS[platform].read_text("utf-8").splitlines()]
    return {(r[1], r[2]): r[3].replace("\\r\\n", "\r\n") for r in rows if r[0] == case}


def _box(vml: str, row: int, column: int) -> NoteBox:
    """The box Excel gave the note on ``(row, column)``, 1-based, read from its VML."""
    for shape in re.findall(r"<v:shape\b(?!type).*?</v:shape>", vml, re.S):
        if f"<x:Row>{row - 1}</x:Row>" in shape and f"<x:Column>{column - 1}</x:Column>" in shape:
            numbers = re.search(r"<x:Anchor>\s*([^<]*?)\s*</x:Anchor>", shape)
            assert numbers is not None
            anchor = tuple(int(x) for x in numbers[1].split(","))
            assert len(anchor) == 8
            style = dict(re.findall(r"(margin-left|margin-top|width|height):([\d.]+)pt", shape))
            return NoteBox(anchor, float(style["margin-left"]), float(style["margin-top"]),  # type: ignore[arg-type]
                           float(style["width"]), float(style["height"]))  # fmt: skip
    raise AssertionError(f"no box at {row},{column}")


def _written(tmp_path: Path, base: Path, platform: str, steps: list[NoteStep]) -> dict[str, str]:
    out = tmp_path / "out.xlsx"
    with xlio.edit.open(base, platform=platform) as package:  # type: ignore[arg-type]
        sheet = package.sheet("Data")
        for step in steps:
            if step.thread is None:
                sheet.set_note(step.row, step.column, step.text, author=step.author, box=step.box)
            else:
                replies, when = step.thread
                sheet.add_comment(step.row, step.column, step.text, author=step.author,
                                  replies=replies, when=when, box=step.box)  # fmt: skip
        package.save(out)
    with zipfile.ZipFile(out) as z:
        names = z.namelist()
        found = {n: z.read(n).decode() for n in names}
    rels = found["xl/worksheets/_rels/sheet1.xml.rels"]
    targets = dict(re.findall(r'Type="[^"]*/([^"/]*)"[^>]*?Target="\.\./([^"]*)"', rels))
    out_parts = {kind: found.get("xl/" + t, "absent") for kind, t in targets.items()}
    out_parts["persons"] = next((v for n, v in found.items() if n.startswith("xl/persons/")),
                                "absent")  # fmt: skip
    out_parts["sheet"] = found["xl/worksheets/sheet1.xml"]
    out_parts["rels"] = rels
    return out_parts


def _ids(text: str) -> str:
    text = GUID.sub("{id}", text)
    return re.sub(r'dT="[^"]*"', 'dT=""', text)


NOTES = {
    "note one": [(1, 1, "first")],
    "note two": [(2, 2, "second"), (1, 1, "first")],
}


@pytest.mark.parametrize("platform", ["mac", "windows"])
@pytest.mark.parametrize("case", list(NOTES))
def test_notes_are_written_as_excel_writes_them(tmp_path, platform, case):
    excel = _records(platform, case)
    base = tmp_path / "plain.xlsx"
    add_parts._plain(base)
    vml = excel["part", "vmlDrawing"]
    steps = [NoteStep(r, c, text, "Author", _box(vml, r, c)) for r, c, text in NOTES[case]]
    ours = _written(tmp_path, base, platform, steps)
    assert _ids(ours["comments"]) == _ids(excel["part", "comments"])
    assert ours["vmlDrawing"] == vml
    assert '<legacyDrawing r:id="rId1"/>' in ours["sheet"]
    assert excel["sheet", "legacyDrawing 0"] == '<legacyDrawing r:id="rId1"/>'
    rels = re.findall(r'Id="(rId\d)" Type="[^"]*/(\w+)"', ours["rels"])
    assert sorted(rels) == [("rId1", "vmlDrawing"), ("rId2", "comments")]


@pytest.mark.parametrize("platform", ["mac", "windows"])
def test_a_note_beside_others_follows_them(tmp_path, platform):
    excel = _records(platform, "note beside")
    base = tmp_path / "notes.xlsx"
    clear_ops._notes(base)
    vml = excel["part", "vmlDrawing"]
    ours = _written(tmp_path, base, platform, [NoteStep(7, 4, "added", "Author", _box(vml, 7, 4))])
    comment = re.compile(r'<comment ref="D7".*?</comment>')
    theirs, mine = comment.search(excel["part", "comments"]), comment.search(ours["comments"])
    assert theirs is not None
    assert mine is not None
    assert _ids(mine[0]) == _ids(theirs[0])
    authors = re.compile(r"<authors>.*?</authors>")
    assert authors.findall(ours["comments"]) == authors.findall(excel["part", "comments"])
    shape = re.compile(r'<v:shape id="_x0000_s1029".*?</v:shape>', re.S)
    assert shape.findall(ours["vmlDrawing"]) == shape.findall(vml)


THREADS = {"thread one": [(1, 1, "first")], "thread two": [(2, 2, "second"), (1, 1, "first")]}


@pytest.mark.parametrize("case", list(THREADS))
def test_threads_are_written_as_excel_writes_them(tmp_path, case):
    excel = _records("windows", case)
    base = tmp_path / "plain.xlsx"
    add_parts._plain(base)
    vml = excel["part", "vmlDrawing"]
    when = datetime.datetime(2026, 12, 5, 18, 5, 29, 610000, tzinfo=datetime.UTC)
    steps = [NoteStep(r, c, text, "Author", _box(vml, r, c), ((), when))
             for r, c, text in THREADS[case]]  # fmt: skip
    ours = _written(tmp_path, base, "windows", steps)
    assert _ids(ours["comments"]) == _ids(excel["part", "comments"])
    assert _ids(ours["threadedComment"]) == _ids(excel["part", "threadedComment"])
    assert _ids(ours["persons"]) == _ids(excel["part", "persons"])
    assert ours["vmlDrawing"] == vml
    # the placeholder's author and revision id are the thread's id
    for ref, tid in re.findall(r'<threadedComment ref="(\w+)"[^>]*? id="(\{[^}]*\})"',
                               ours["threadedComment"]):  # fmt: skip
        assert f'<comment ref="{ref}" authorId="' in ours["comments"]
        assert f"<author>tc={tid}</author>" in ours["comments"]
        assert f'xr:uid="{tid}"' in ours["comments"]
    person = re.findall(r'personId="(\{[^}]*\})"', ours["threadedComment"])
    assert len(set(person)) == 1
    assert f'id="{person[0]}"' in ours["persons"]


def test_when_is_utc_to_hundredths():
    from xlio._notes_write import _when

    pacific = datetime.timezone(datetime.timedelta(hours=-8))
    assert _when(datetime.datetime(2026, 12, 5, 10, 5, 29, 619999, tzinfo=pacific)) == (
        "2026-12-05T18:05:29.61"
    )


def test_a_note_replaces_the_cell_s_and_a_thread_refuses_one(tmp_path):
    base, first, out = tmp_path / "plain.xlsx", tmp_path / "first.xlsx", tmp_path / "out.xlsx"
    add_parts._plain(base)
    box = NoteBox((1, 15, 0, 2, 3, 31, 4, 1), 59.25, 1.5, 108, 59.25)
    with xlio.edit.open(base) as package:
        package.sheet("Data").set_note(1, 1, "old", author="Ann", box=box)
        package.save(first)
    with xlio.edit.open(first) as package:
        sheet = package.sheet("Data")
        sheet.set_note(1, 1, "new", author="Bob", box=box)
        package.save(out)
    with xlio.open(out) as wb:
        notes = wb["Data"].comments
    assert [(c.ref, c.author, c.text.text if hasattr(c.text, "text") else c.text)
            for c in notes] == [("A1", "Bob", "new")]  # fmt: skip
    with zipfile.ZipFile(out) as z:
        vml = z.read("xl/drawings/vmlDrawing1.vml").decode()
    assert vml.count("<v:shape ") == 1
    assert "z-index:1;" in vml
    with xlio.edit.open(out) as package:
        package.sheet("Data").add_comment(1, 1, "t", author="Ann", box=box)
        with pytest.raises(ValueError, match="has a note"):
            package.save(tmp_path / "again.xlsx")


def test_replies_follow_their_comment(tmp_path):
    """Not captured: each reply a threaded comment with its ``parentId``, and a ``Reply:`` line."""
    base, out = tmp_path / "plain.xlsx", tmp_path / "out.xlsx"
    add_parts._plain(base)
    box = NoteBox((1, 15, 0, 2, 3, 31, 4, 1), 59.25, 1.5, 108, 59.25)
    with xlio.edit.open(base) as package:
        package.sheet("Data").add_comment(
            1, 1, "first", author="Ann", replies=[("Bob", "second"), ("Ann", "third")], box=box
        )
        package.save(out)
    with xlio.open(out) as wb:
        (thread,) = [t for t in wb["Data"].threaded_comments if t.parent_id is None]
        replies = [t for t in wb["Data"].threaded_comments if t.parent_id is not None]
        persons = wb.persons
    assert [r.text for r in replies] == ["second", "third"]
    assert {r.parent_id for r in replies} == {thread.id}
    assert sorted(p.display_name for p in persons.values()) == ["Ann", "Bob"]
    with zipfile.ZipFile(out) as z:
        comments = z.read("xl/comments1.xml").decode()
    assert comments.endswith("first\r\nReply:\r\n    second\r\nReply:\r\n    third</t></text>"
                             "</comment></commentList></comments>")  # fmt: skip


def test_a_box_is_checked():
    with pytest.raises(ValueError, match="8 whole numbers"):
        NoteBox((1, 15, 0, 2), 0, 0, 1, 1)  # type: ignore[arg-type]
    with pytest.raises(ValueError, match="finite"):
        NoteBox((1, 15, 0, 2, 3, 31, 4, 1), float("nan"), 0, 1, 1)


def test_a_cell_takes_one_thread(tmp_path):
    base = tmp_path / "plain.xlsx"
    add_parts._plain(base)
    box = NoteBox((1, 15, 0, 2, 3, 31, 4, 1), 59.25, 1.5, 108, 59.25)
    with xlio.edit.open(base) as package:
        sheet = package.sheet("Data")
        sheet.add_comment(1, 1, "a", author="Ann", box=box)
        with pytest.raises(ValueError, match="one threaded comment"):
            sheet.set_note(1, 1, "b", box=box)
        with pytest.raises(ValueError, match="one threaded comment"):
            sheet.add_comment(1, 1, "c", author="Ann", box=box)
