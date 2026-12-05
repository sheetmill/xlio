"""Several writers' changes to one worksheet child, run in turn (private).

Each writer behind ``xlio.edit.Sheet`` gives hooks (a child as written, and the namespace prefix,
to the child to write in its place: ``b""`` for none, ``None`` to leave it) and inserts (the
children that follow a child in the schema, and the child to write where the sheet has none).
:func:`combine` runs them on each child in the order given: a child a stage empties is made
again by a later stage that inserts one. Inserts are kept in the schema's order, so that two
children added before the same one are written in order.
"""

from __future__ import annotations

from collections.abc import Callable, Collection, Mapping, Sequence

__all__ = ["Hook", "Insert", "combine"]

Hook = Callable[[bytes, bytes], bytes | None]
Insert = tuple[Collection[str], Callable[[bytes], bytes]]
Stage = tuple[Mapping[str, Hook], Mapping[str, Insert]]

# A worksheet's children in the schema's order (ECMA-376 Part 1, 18.3.1.99).
ORDER = ("sheetPr", "dimension", "sheetViews", "sheetFormatPr", "cols", "sheetData",
         "sheetCalcPr", "sheetProtection", "protectedRanges", "scenarios", "autoFilter",
         "sortState", "dataConsolidate", "customSheetViews", "mergeCells", "phoneticPr",
         "conditionalFormatting", "dataValidations", "hyperlinks", "printOptions", "pageMargins",
         "pageSetup", "headerFooter", "rowBreaks", "colBreaks", "customProperties", "cellWatches",
         "ignoredErrors", "smartTags", "drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF",
         "picture", "oleObjects", "controls", "webPublishItems", "tableParts",
         "extLst")  # fmt: skip


def _runner(stages: Sequence[tuple[Hook | None, Insert | None]]) -> Hook:
    def run(element: bytes, prefix: bytes) -> bytes | None:
        current, changed = element, False
        for hook, insert in stages:
            if not current:
                if insert is not None:
                    current, changed = insert[1](prefix), True
            elif hook is not None:
                out = hook(current, prefix)
                if out is not None:
                    current, changed = out, True
        return current if changed else None

    return run


def _fresh(run: Hook) -> Callable[[bytes], bytes]:
    return lambda prefix: run(b"", prefix) or b""


def combine(stages: Sequence[Stage]) -> tuple[dict[str, Hook], dict[str, Insert]]:
    """One hook and one insert per child, running ``stages`` in turn."""
    names = sorted({n for hooks, inserts in stages for n in (*hooks, *inserts)},
                   key=lambda n: ORDER.index(n) if n in ORDER else len(ORDER))  # fmt: skip
    hooks: dict[str, Hook] = {}
    inserts: dict[str, Insert] = {}
    for name in names:
        own = [(h.get(name), i.get(name)) for h, i in stages if name in h or name in i]
        run = _runner(own)
        hooks[name] = run
        following = next((i[0] for _, i in own if i is not None), None)
        if following is not None:
            inserts[name] = (following, _fresh(run))
    return hooks, inserts
