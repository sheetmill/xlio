"""Hyperlinks set on a range, as Excel writes them.

Private, behind the writer ``xlio.edit``'s ``Sheet`` will offer (no public name yet). What
Excel writes (``tests/captures/windows/clear_ops.tsv``, ``add_parts`` and ``note_anchor``, their
saves of links): one ``<hyperlink>`` per link in ``<hyperlinks>``, attributes in the schema's order
(``ref``, ``r:id``, ``location``, ``tooltip``, ``display``) and a revision id (``xr:uid``) where
the sheet declares its namespace; an external target is a relationship of the sheet with
``TargetMode="External"``. A link replaces every link its range touches, as clearing them would
(``_clear``). The cell's style is the caller's.
"""

from __future__ import annotations

import re
import uuid
from collections.abc import Callable, Sequence
from dataclasses import dataclass

import xlio
from xlio._clear import Box, _links_hook, _touched, _unrelate, ref_of
from xlio._edit import PackageEdit

__all__ = ["HYPERLINK", "LinkStep", "prepare"]

HYPERLINK = "http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
# The worksheet's children after hyperlinks (ECMA-376 Part 1, 18.3.1.99).
AFTER_HYPERLINKS = ("printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks",
                    "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags",
                    "drawing", "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture",
                    "oleObjects", "controls", "webPublishItems", "tableParts",
                    "extLst")  # fmt: skip


@dataclass(frozen=True)
class LinkStep:
    """A link on ``box``: an external ``target`` or an internal ``location``."""

    box: Box
    target: str | None = None
    location: str | None = None
    tooltip: str | None = None
    display: str | None = None


def _escape(text: str) -> str:
    return (
        text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")
    )


def _element(prefix: bytes, step: LinkStep, rid: str | None, uid: bool) -> bytes:
    attrs = [("ref", ref_of(step.box))]
    if rid is not None:
        attrs.append(("r:id", rid))
    for name, value in (("location", step.location), ("tooltip", step.tooltip),
                        ("display", step.display)):  # fmt: skip
        if value is not None:
            attrs.append((name, _escape(value)))
    if uid:
        attrs.append(("xr:uid", "{" + str(uuid.uuid4()).upper() + "}"))
    body = "".join(f' {k}="{v}"' for k, v in attrs)
    return b"<" + prefix + b"hyperlink" + body.encode() + b"/>"


def prepare(
    edit: PackageEdit, sheet: xlio.Sheet, part: str, steps: Sequence[LinkStep], declares_xr: bool
) -> tuple[
    dict[str, Callable[[bytes, bytes], bytes | None]],
    dict[str, tuple[Sequence[str], Callable[[bytes], bytes]]],
]:
    """Make ``steps``' relationships in ``edit``; returns the element hooks and the inserts.

    ``declares_xr``: the sheet's root declares the revision namespace, so links get an id.
    """
    for step in steps:
        if (step.target is None) == (step.location is None):
            raise ValueError("a link needs a target or a location, not both")
    boxes = [s.box for s in steps]
    stored = sheet.hyperlinks
    gone = [h for h in stored if _touched(h.ref, boxes)]
    kept = {h.relationship_id for h in stored if h not in gone}
    for unused in {h.relationship_id for h in gone if h.relationship_id} - kept:
        _unrelate(edit, part, unused)
    made = [
        (s, edit.relate(part, s.target, HYPERLINK, external=True) if s.target else None)
        for s in steps
    ]
    # A later step on the same cells replaces an earlier one.
    final = [(s, rid) for k, (s, rid) in enumerate(made)
             if not any(_touched(ref_of(s.box), [t.box]) for t, _ in made[k + 1 :])]  # fmt: skip
    for s, rid in made:
        if (s, rid) not in final and rid is not None:
            _unrelate(edit, part, rid)

    def links(prefix: bytes) -> bytes:
        return b"".join(_element(prefix, s, rid, declares_xr) for s, rid in final)

    clear = _links_hook(boxes)

    def hook(element: bytes, prefix: bytes) -> bytes | None:
        kept_element = clear(element, prefix)
        base = element if kept_element is None else kept_element
        if not base:
            return b"<" + prefix + b"hyperlinks>" + links(prefix) + b"</" + prefix + b"hyperlinks>"
        close = re.search(rb"</(?:[\w.-]+:)?hyperlinks>\s*$", base)
        if close is None:  # <hyperlinks/>
            return b"<" + prefix + b"hyperlinks>" + links(prefix) + b"</" + prefix + b"hyperlinks>"
        return base[: close.start()] + links(prefix) + base[close.start() :]

    def insert(prefix: bytes) -> bytes:
        return b"<" + prefix + b"hyperlinks>" + links(prefix) + b"</" + prefix + b"hyperlinks>"

    return {"hyperlinks": hook}, {"hyperlinks": (AFTER_HYPERLINKS, insert)}
