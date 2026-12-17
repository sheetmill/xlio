"""A package written again, with no edit made since, gives the bytes of its last write."""

from __future__ import annotations

import inspect
import io
import zipfile
from pathlib import Path

import pytest

import xlio
import xlio.edit
from xlio import _fresh
from xlio._pivot_write import marked_clean

BASE = Path(__file__).parent / "files" / "excel" / "book_base.xlsx"


@pytest.fixture
def written(monkeypatch: pytest.MonkeyPatch) -> list[int]:
    """The writes done afresh (each a call of ``_write_fresh``)."""
    done: list[int] = []
    fresh = xlio.edit.Package._write_fresh

    def spy(self, *args):  # type: ignore[no-untyped-def]
        done.append(1)
        return fresh(self, *args)

    monkeypatch.setattr(xlio.edit.Package, "_write_fresh", spy)
    monkeypatch.setattr(xlio.edit, "_CHECK", False)
    return done


def _bytes(package: xlio.edit.Package, **kw: object) -> bytes:
    out = io.BytesIO()
    package.save_to(out, **kw)  # type: ignore[arg-type]
    return out.getvalue()


def _first(package: xlio.edit.Package) -> str:
    return package.sheet_names[0]


def test_a_write_with_no_edit_since_is_given_again(written):
    with xlio.edit.open(BASE) as package:
        package.sheet(_first(package)).set(1, 1, 5.0)
        first = _bytes(package)
        assert _bytes(package) == first
        with package.workbook() as book:
            assert book.sheet(0).cells().__next__().value == 5.0
        assert len(written) == 1


def test_an_edit_after_a_write_writes_afresh(written):
    with xlio.edit.open(BASE) as package:
        sheet = package.sheet(_first(package))
        sheet.set(1, 1, 5.0)
        first = _bytes(package)
        sheet.set(1, 1, 6.0)
        second = _bytes(package)
        assert second != first
        assert len(written) == 2
        package.styles.cell_format(0, xlio.edit.Change(bold=True))
        assert _bytes(package) != second
        assert len(written) == 3


def test_reading_calls_keep_the_write(written):
    with xlio.edit.open(BASE) as package:
        name = _first(package)
        package.styles  # noqa: B018 - taken up before the write: from then on written from it
        first = _bytes(package)
        package.sheet(name)
        package.read(package.workbook_part)
        package.relationships(package.workbook_part)
        package.exists("xl/styles.xml")
        package.styles.first_identical(0)
        assert _bytes(package) == first
        assert len(written) == 1


@pytest.mark.parametrize(
    "cls", [xlio.edit.Styles, xlio.edit.Sheet, xlio.edit.Workbook, xlio.edit.Package]
)
def test_every_public_method_but_the_reading_ones_counts_as_an_edit(cls):
    read_only = xlio.edit._READ_ONLY.get(cls, frozenset())
    methods = {
        n: m for n, m in vars(cls).items() if not n.startswith("_") and inspect.isfunction(m)
    }
    assert methods
    for name, method in methods.items():
        assert hasattr(method, "__wrapped__") == (name not in read_only), name
    assert read_only <= set(methods)


def test_each_edit_call_moves_the_count():
    with xlio.edit.open(BASE) as package:
        before = xlio.edit._generation
        package.sheet(_first(package)).set(2, 2, "x")
        assert xlio.edit._generation > before


def test_other_arguments_or_platform_write_afresh(written):
    with xlio.edit.open(BASE) as package:
        package.sheet(_first(package)).set(1, 1, 5.0)
        _bytes(package)
        _bytes(package, full_calc_on_load=True)
        _bytes(package, drop_calc_chain=True)
        package.platform = "mac"
        _bytes(package)
        assert len(written) == 4


def test_a_write_that_draws_a_random_value_is_written_afresh(written, monkeypatch):
    fresh = xlio.edit.Package._write_fresh

    def drawing(self, *args):  # type: ignore[no-untyped-def]
        _fresh.guid()  # as a write that gives a new part its uid
        return fresh(self, *args)

    monkeypatch.setattr(xlio.edit.Package, "_write_fresh", drawing)
    with xlio.edit.open(BASE) as package:
        package.sheet(_first(package)).set(1, 1, 5.0)
        assert _bytes(package) == _bytes(package)
        assert len(written) == 2
        assert package._last_write is None


def test_a_stream_not_empty_is_written_afresh(written):
    with xlio.edit.open(BASE) as package:
        package.sheet(_first(package)).set(1, 1, 5.0)
        first = _bytes(package)
        out = io.BytesIO(b"head")
        out.seek(4)
        package.save_to(out)
        assert len(written) == 2  # its offsets count from the stream's start
        out = io.BytesIO(b"tail")
        package.save_to(out)
        assert len(written) == 3
        assert out.getvalue() == first


def test_the_check_finds_a_write_given_again_that_differs(monkeypatch):
    monkeypatch.setattr(xlio.edit, "_CHECK", True)
    with xlio.edit.open(BASE) as package:
        package.sheet(_first(package)).set(1, 1, 5.0)
        _bytes(package)
        key, data = package._last_write  # type: ignore[misc]
        package._last_write = (key, data + b"!")
        with pytest.raises(AssertionError, match="remembered write"):
            _bytes(package)


# A pivot cache's source, taken as kept from the stored package ----------------------------------


def _kept(monkeypatch: pytest.MonkeyPatch) -> list[bool]:
    """What ``_source_kept`` answers, in order."""
    answers: list[bool] = []
    kept = xlio.edit.Package._source_kept

    def spy(self, *args):  # type: ignore[no-untyped-def]
        answers.append(kept(self, *args))
        return answers[-1]

    monkeypatch.setattr(xlio.edit.Package, "_source_kept", spy)
    return answers


def _cache_after(change, data: bytes | None = None) -> bytes:  # type: ignore[no-untyped-def]
    from tests.test_pivot_stale import CACHE, _marked

    out = io.BytesIO()
    with xlio.edit.open(io.BytesIO(_marked() if data is None else data)) as package:
        change(package)
        package.save_to(out)
    with zipfile.ZipFile(out) as z:
        return z.read(CACHE)


@pytest.mark.parametrize("check", [False, True])
def test_a_cell_set_outside_the_source_keeps_it_without_a_read_back(monkeypatch, check):
    from tests.test_pivot_stale import _marked

    data = _marked()
    monkeypatch.setattr(xlio.edit, "_CHECK", check)
    answers = _kept(monkeypatch)
    opened: list[int] = []
    real_open = xlio.open

    def counted(*a, **k):  # type: ignore[no-untyped-def]
        opened.append(1)
        return real_open(*a, **k)

    monkeypatch.setattr(xlio, "open", counted)
    assert marked_clean(_cache_after(lambda p: p.sheet("Data").set(2, 30, 5.0), data))
    assert answers == [True]
    assert len(opened) == (1 if check else 0)  # the check reads the edited package back


def test_a_cell_set_inside_the_source_is_compared():
    from tests.test_pivot_stale import _amount

    change, _ = _amount(8888.0)
    assert not marked_clean(_cache_after(change))


@pytest.mark.parametrize(
    "change",
    [
        lambda p: (p.sheet("Data").set(2, 30, 5.0), p.sheet("Data").set_rows(1, 1, _HIDDEN)),
        lambda p: (p.sheet("Data").set(2, 30, 5.0), p.sheet("Data").merge(40, 1, 40, 2)),
        lambda p: (p.sheet("Data").set(2, 30, 5.0), p.set("xl/sharedStrings.xml", _strings(p))),
    ],
    ids=["row format", "merge", "strings replaced"],
)
def test_any_other_change_waiting_compares_the_source(monkeypatch, change):
    answers = _kept(monkeypatch)
    _cache_after(change)
    assert answers == [False]


_HIDDEN = xlio.edit.RowChange(hidden=True)


def _strings(package: xlio.edit.Package) -> bytes:
    return package.read("xl/sharedStrings.xml")


def test_the_styles_taken_up_after_a_write_make_the_next_one_afresh(written):
    """From then on the styles part is written from the edit (deflated), not copied as stored."""
    with xlio.edit.open(BASE) as package:
        package.sheet(_first(package)).set(1, 1, 5.0)
        _bytes(package)
        package.styles  # noqa: B018
        _bytes(package)
        assert len(written) == 2


def test_a_write_that_adds_to_the_styles_is_not_given_again(written, monkeypatch):
    """A merge's cells get formats of their own as the package is written: the next write adds
    others, as it always has, so neither is given again."""
    fresh = xlio.edit.Package._write_fresh

    def adding(self, *args):  # type: ignore[no-untyped-def]
        self.styles._edit.copy_format(0)  # as a merge's layout does
        return fresh(self, *args)

    monkeypatch.setattr(xlio.edit.Package, "_write_fresh", adding)
    with xlio.edit.open(BASE) as package:
        package.styles  # noqa: B018
        first, second = _bytes(package), _bytes(package)
        assert first != second
        assert len(written) == 2
