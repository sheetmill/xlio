"""Readings of parts kept across workbooks: the same stored part is read once (private).

A process reading the same package again and again (an edit read back after each change, a
package written and opened afresh) reads the same parts each time. A reading kept here is found
by the part as stored: its name, its archive entry (method, CRC, sizes) and a digest of its
compressed bytes, with whatever else the reading depends on and the limits it was read under.

What is kept holds nothing that can change but elements (an ``Unparsed`` element), and each
workbook given a reading gets its own copy of each element, so none sees another's changes; a
reading is kept only once its key has been met before, so a package read once pays only for the
digest. A part read from here counts toward the limits as its reading would
(``Package.add_bytes``); one that fails to read is never kept.
"""

from __future__ import annotations

import collections
import copy
import dataclasses
import datetime
import enum
import xml.etree.ElementTree as ET
from collections.abc import Hashable
from typing import Any

CHECK = False
"""Set by the tests: each reading given from here is also read afresh and compared (``same``)."""

_ENTRIES = 4096
_WEIGHT = 64 << 20  # the stored size of the parts whose readings are kept, in all
_SEEN = 65_536

Path = tuple[str | int, ...]  # a field's name or a tuple's index, step by step, to an element
_kept: collections.OrderedDict[Hashable, tuple[Any, int, tuple[Path, ...]]] = (
    collections.OrderedDict()
)
_seen: dict[Hashable, None] = {}
_weight = 0

_PLAIN = (type(None), bool, int, float, complex, str, bytes, enum.Enum, datetime.date,
          datetime.time, datetime.timedelta)  # fmt: skip


def get(key: Hashable | None) -> Any:
    """The reading kept for ``key``, its elements copied, or ``None``."""
    if key is None:
        return None
    found = _kept.get(key)
    if found is None:
        return None
    _kept.move_to_end(key)
    value, _, paths = found
    return _thawed(value, paths) if paths else value


def offer(
    key: Hashable | None, value: Any, weight: int, *, skip: frozenset[str] = frozenset()
) -> None:
    """Keep ``value`` for ``key`` if the key was met before and the value can be shared.

    ``weight``: the stored size of the parts it was read from. ``skip``: fields of a dataclass
    value that a workbook replaces with its own when given it.
    """
    global _weight
    if key is None or key in _kept or weight > _WEIGHT:
        return
    if key not in _seen:
        if len(_seen) >= _SEEN:
            _seen.clear()
        _seen[key] = None
        return
    paths = elements(value, skip)
    if paths is None:
        return
    _kept[key] = (value, weight, tuple(paths))
    _weight += weight
    while len(_kept) > _ENTRIES or _weight > _WEIGHT:
        _, (_, w, _) = _kept.popitem(last=False)
        _weight -= w


def clear() -> None:
    """Forget every reading kept and every key met."""
    global _weight
    _kept.clear()
    _seen.clear()
    _weight = 0


def elements(value: Any, skip: frozenset[str] = frozenset()) -> list[Path] | None:
    """The paths to the elements in ``value``, or ``None`` where it holds more that can change.

    Plain values, tuples, frozensets and frozen dataclasses of them can be shared, and elements
    reached through tuples and dataclasses (each workbook gets its own copy); ``skip`` names
    top-level fields left out.
    """
    out: list[Path] = []
    stack: list[tuple[Any, Path, bool]] = [(value, (), False)]
    while stack:
        item, path, in_set = stack.pop()
        if isinstance(item, _PLAIN):
            continue
        if isinstance(item, ET.Element):
            if in_set:
                return None
            out.append(path)
        elif isinstance(item, tuple):
            stack.extend((v, (*path, k), in_set) for k, v in enumerate(item))
        elif isinstance(item, frozenset):
            stack.extend((v, path, True) for v in item)
        elif dataclasses.is_dataclass(item) and not isinstance(item, type):
            if not item.__dataclass_params__.frozen:  # type: ignore[attr-defined]
                return None
            names = [f.name for f in dataclasses.fields(item)]
            stack.extend((getattr(item, n), (*path, n), in_set)
                         for n in names if not (path == () and n in skip))  # fmt: skip
        else:
            return None
    return out


def _thawed(value: Any, paths: tuple[Path, ...]) -> Any:
    """``value`` with each element at ``paths`` copied, and what holds them rebuilt."""
    if paths == ((),):
        return copy.deepcopy(value)
    steps: dict[str | int, list[Path]] = {}
    for path in paths:
        steps.setdefault(path[0], []).append(path[1:])
    if isinstance(value, tuple):
        items = list(value)
        for k, rest in steps.items():
            items[int(k)] = _thawed(items[int(k)], tuple(rest))
        if hasattr(value, "_fields"):  # a named tuple
            return type(value)._make(items)  # type: ignore[attr-defined]
        return tuple(items)
    new = copy.copy(value)  # the same fields, no __init__ run again
    for name, rest in steps.items():
        object.__setattr__(new, str(name), _thawed(getattr(value, str(name)), tuple(rest)))
    return new


def _canonical(value: Any) -> Any:
    """``value`` with its elements as their XML and its dataclasses as their every field."""
    if isinstance(value, ET.Element):
        return ("element", ET.tostring(value))
    if isinstance(value, tuple):
        return (type(value).__name__, tuple(_canonical(v) for v in value))
    if isinstance(value, frozenset):
        return frozenset(_canonical(v) for v in value)
    if dataclasses.is_dataclass(value) and not isinstance(value, type):
        fields = dataclasses.fields(value)
        return (type(value).__name__,
                tuple((f.name, _canonical(getattr(value, f.name))) for f in fields))  # fmt: skip
    if callable(value):
        return ("callable",)  # a workbook's own (its cache records)
    return value


def same(kept: Any, fresh: Any) -> None:
    """Raise ``AssertionError`` where a reading given from here differs from one read afresh."""
    if _canonical(kept) != _canonical(fresh):
        raise AssertionError(f"a reading kept differs from the part read now: {kept!r:.200}")
