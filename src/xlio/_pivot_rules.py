"""Conditional formats made and cleared over a pivot table's values, in one edit with the table.

As Excel's New Rule dialog and its Clear Rules do
(``tests/captures/windows/pivot_conditions_selected_1.tsv`` to ``_4.tsv``): a rule over values
alone is the table's, its areas (``_pivot_select``) in the table's part.
A change is said in the items of the table as the edit finds it: as stored, which a refresh made
later in the edit then carries, or as a refresh made earlier leaves it.
"""

from __future__ import annotations

from collections.abc import Callable, Mapping, Sequence
from dataclasses import dataclass
from typing import NamedTuple

from xlio._clear import Box, _meets, cut
from xlio._pivot_select import Shape, laid

__all__ = ["FIRST_TOKEN", "Change", "Changes", "Table", "areas_of", "boxes_of"]

FIRST_TOKEN = 2_000_000_000
"""Names a rule an edit makes until its priority is known: above any a file holds."""


class Change(NamedTuple):
    """A rule as the edit leaves it."""

    areas: tuple[bytes, ...] | None  # None: it goes
    boxes: tuple[Box, ...] | None


Changes = dict[int, Change]
"""By the rule's priority, or its token."""


class Rule(NamedTuple):
    """A rule of a table's, where it applies now."""

    boxes: tuple[Box, ...]
    visual: bool


@dataclass
class Table:
    """A pivot table where the edit has it, and its rules."""

    key: str  # its part, or a name of its own while it has none; "": rules no table names
    name: str
    shape: Callable[[], Shape | None]
    rules: Mapping[int, Rule]
    changes: Changes  # where a change to its rules is kept

    def made(self, boxes: Sequence[Box]) -> Change | None:
        """A rule over ``boxes``; ``None`` where they are not all the table's values."""
        shape = self.shape()
        found = laid(shape, boxes) if shape is not None else None
        if found is None:
            return None
        return Change(tuple(a for a, _ in found), tuple(b for _, held in found for b in held))

    def cleared(self, box: Box) -> Changes:
        """The rules that lose the cells of ``box``, each as it is left.

        Raises:
            ValueError: One over cells that are not the table's values as it is laid out.
        """
        out: Changes = {}
        for priority, rule in self.rules.items():
            if not any(_meets(b, box) for b in rule.boxes):
                continue
            # the areas by the pieces in Excel's order, the range as a visual rule's is written
            # (tests/captures/windows/pivot_conditions_selected_4.tsv, clear_cell)
            left = cut(rule.boxes, box, visual=rule.visual)
            if not left:
                out[priority] = Change(None, None)
            elif not self.key:
                out[priority] = Change((), tuple(left))
            else:
                made = self.made(cut(rule.boxes, box))
                if made is None:
                    raise ValueError(f"a conditional format of pivot table {self.name!r} over "
                                     "cells that are not its values")  # fmt: skip
                out[priority] = made._replace(boxes=tuple(left))
        return out


def areas_of(changes: Mapping[int, Change]) -> dict[int, Sequence[bytes] | None]:
    return {k: c.areas for k, c in changes.items()}


def boxes_of(changes: Mapping[int, Change]) -> dict[int, Sequence[Box] | None]:
    return {k: c.boxes for k, c in changes.items()}
