"""Form controls: a sheet's ``<controls>`` entries, their ``ctrlProps`` parts, and VML text.

Not yet public. Excel keeps two copies of a form control: the VML shape (``x:ClientData``) and,
from Excel 2010, a ``ctrlProps`` part with an entry in the sheet's ``<controls>``. Both are read;
which one Excel takes where they disagree is the consumer's to decide. Strings are spelled as the
file stores them; numbers are typed (a VML font size, stored in twentieths, in points).
"""

from __future__ import annotations

import html
import re
import xml.etree.ElementTree as ET
from collections.abc import Mapping
from dataclasses import dataclass, field

from xlio._drawing import Anchor, _marker
from xlio._types import flag, integer, local


@dataclass(frozen=True, slots=True)
class _FormControl:
    object_type: str | None = None
    checked: str | None = None
    first_button: bool | None = None
    sel: int | None = None
    sel_type: str | None = None
    multi_sel: str | None = None
    val: int | None = None
    min: int | None = None
    max: int | None = None
    inc: int | None = None
    page: int | None = None
    dx: int | None = None
    horizontal: bool | None = None
    drop_lines: int | None = None
    drop_style: str | None = None
    fmla_link: str | None = None
    fmla_range: str | None = None
    fmla_group: str | None = None
    no_three_d: bool | None = None
    text_h_align: str | None = None
    text_v_align: str | None = None
    lock_text: bool | None = None
    items: tuple[str, ...] = ()
    part: str = ""
    source: ET.Element | None = field(default=None, compare=False, repr=False)


def _optional_flag(element: ET.Element, name: str) -> bool | None:
    text = element.get(name)
    return None if text is None else flag(text, False)


def read_form_control(root: ET.Element, part: str) -> _FormControl:
    """A ``ctrlProps`` part's ``formControlPr``."""
    get = root.get
    listed = next((c for c in root if local(c.tag) == "itemLst"), None)
    return _FormControl(
        get("objectType"),
        get("checked"),
        _optional_flag(root, "firstButton"),
        integer(get("sel")),
        get("selType"),
        get("multiSel"),
        integer(get("val")),
        integer(get("min")),
        integer(get("max")),
        integer(get("inc")),
        integer(get("page")),
        integer(get("dx")),
        _optional_flag(root, "horiz"),
        integer(get("dropLines")),
        get("dropStyle"),
        get("fmlaLink"),
        get("fmlaRange"),
        get("fmlaGroup"),
        _optional_flag(root, "noThreeD"),
        get("textHAlign"),
        get("textVAlign"),
        _optional_flag(root, "lockText"),
        tuple(
            i.get("val", "")
            for i in (listed if listed is not None else ())
            if local(i.tag) == "item"
        ),
        part,
        root,
    )


@dataclass(frozen=True, slots=True)
class _Control:
    shape_id: int | None
    name: str | None
    relationship_id: str | None
    part: str | None
    anchor: Anchor | None = None
    move_with_cells: bool | None = None
    size_with_cells: bool | None = None
    macro: str | None = None
    alt_text: str | None = None
    print: bool | None = None
    locked: bool | None = None
    disabled: bool | None = None
    source: ET.Element | None = field(default=None, compare=False, repr=False)


_REL = "/relationships}id"


def read_controls(controls: ET.Element, targets: Mapping[str, str | None]) -> tuple[_Control, ...]:
    """A ``<controls>`` element's entries, each ``mc:AlternateContent`` taken at its choice.

    Args:
        controls: The ``<controls>`` element.
        targets: Relationship id → the part it names (a ``ctrlProps`` part), or ``None``.
    """
    entries: list[ET.Element] = []
    for child in controls:
        if local(child.tag) == "control":
            entries.append(child)
        elif local(child.tag) == "AlternateContent":
            # Excel understands x14, which every control's choice requires; the fallback holds
            # the same control without its properties.
            branch = next((b for b in child if local(b.tag) == "Choice"), None)
            if branch is None:
                branch = next((b for b in child if local(b.tag) == "Fallback"), None)
            entries.extend(
                c for c in (branch if branch is not None else ()) if local(c.tag) == "control"
            )
    out = []
    for entry in entries:
        rid = next((v for k, v in entry.attrib.items() if k.endswith(_REL)), None)
        pr = next((c for c in entry if local(c.tag) == "controlPr"), None)
        anchor_element = (
            next((c for c in pr if local(c.tag) == "anchor"), None) if pr is not None else None
        )
        anchor = None
        if anchor_element is not None:
            ends = {local(c.tag): c for c in anchor_element}
            from_, to = _marker(ends.get("from")), _marker(ends.get("to"))
            anchor = Anchor("twoCell", from_, to)
        pget = pr.get if pr is not None else ET.Element("x").get
        out.append(
            _Control(
                integer(entry.get("shapeId")),
                entry.get("name"),
                rid,
                targets.get(rid) if rid is not None else None,
                anchor,
                _optional_flag(anchor_element, "moveWithCells")
                if anchor_element is not None
                else None,
                _optional_flag(anchor_element, "sizeWithCells")
                if anchor_element is not None
                else None,
                pget("macro") or None,
                pget("altText"),
                None if pget("print") is None else flag(pget("print"), True),
                None if pget("locked") is None else flag(pget("locked"), True),
                None if pget("disabled") is None else flag(pget("disabled"), False),
                entry,
            )
        )
    return tuple(out)


# VML text and client data -----------------------------------------------------------------------

# Every pattern stops at the next "<" or is bounded, so the scan is linear in the part's size.
_TEXTBOX = re.compile(rb"<(?:[\w.-]{1,40}:)?textbox\b[^<>]{0,4096}>")
_TEXTBOX_END = re.compile(rb"</(?:[\w.-]{1,40}:)?textbox\s*>")
_TAG = re.compile(rb"<(/?)([A-Za-z][\w.-]{0,40})\b([^<>]{0,4096})>|([^<]+)")
_ATTR = re.compile(rb"""([\w:.-]{1,80})\s*=\s*(?:"([^"]{0,4096})"|'([^']{0,4096})')""")
_CLIENT = re.compile(rb"<(?:[\w.-]{1,40}:)?ClientData\b[^<>]{0,4096}>")
_CLIENT_END = re.compile(rb"</(?:[\w.-]{1,40}:)?ClientData\s*>")
_CLIENT_FIELD = re.compile(
    rb"<(?:[\w.-]{1,40}:)?([A-Za-z_][\w.-]{0,80})\b[^<>]{0,1024}?(/>|>([^<]{0,4096})(?=<|\Z))"
)


@dataclass(frozen=True, slots=True)
class _VmlRun:
    text: str
    paragraph: int
    face: str | None = None
    size: float | None = None
    color: str | None = None
    bold: bool = False
    italic: bool = False
    underline: bool = False


def _attrs(text: bytes) -> dict[str, str]:
    return {
        m[1].decode(): html.unescape((m[2] if m[2] is not None else m[3] or b"").decode())
        for m in _ATTR.finditer(text)
    }


def vml_text(body: bytes) -> tuple[_VmlRun, ...]:
    """The runs of a VML shape's text box (``v:textbox``), by bounded regular expressions.

    ``div`` and ``p`` start a paragraph, as ``br`` does; ``font``, ``b``, ``i`` and ``u`` set a
    run's face, size, color and weight.
    """
    start = _TEXTBOX.search(body)
    if start is None:
        return ()
    end = _TEXTBOX_END.search(body, start.end())
    region = body[start.end() : end.start() if end is not None else len(body)]
    fonts: list[dict[str, str]] = []
    bold = italic = underline = 0
    paragraph = -1
    runs: list[_VmlRun] = []
    for m in _TAG.finditer(region):
        if m[4] is not None:
            text = html.unescape(m[4].decode("utf-8", "replace"))
            if not text.strip() and not runs:
                continue
            font = fonts[-1] if fonts else {}
            size = integer(font.get("size"))
            runs.append(
                _VmlRun(
                    text, max(paragraph, 0), font.get("face"),
                    size / 20 if size is not None else None, font.get("color"),
                    bold > 0, italic > 0, underline > 0,
                )
            )  # fmt: skip
            continue
        closing, name = m[1] == b"/", m[2].decode().lower()
        if (name in ("div", "p") and not closing) or name == "br":
            paragraph += 1
        elif name == "font":
            if closing:
                if fonts:
                    fonts.pop()
            else:
                inherited = dict(fonts[-1]) if fonts else {}
                fonts.append(inherited | _attrs(m[3]))
        elif name == "b":
            bold += -1 if closing else 1
        elif name == "i":
            italic += -1 if closing else 1
        elif name == "u":
            underline += -1 if closing else 1
    return tuple(r for r in runs if r.text.strip() or r.text == " ")


def client_fields(body: bytes) -> tuple[tuple[str, str], ...]:
    """Every child of a VML shape's ``x:ClientData``, in order, repeated names kept."""
    client = _CLIENT.search(body)
    if client is None or client[0].rstrip(b">").rstrip().endswith(b"/"):
        return ()
    close = _CLIENT_END.search(body, client.end())
    region = body[client.end() : close.start() if close is not None else len(body)]
    return tuple(
        (f[1].decode(), (f[3] or b"").decode("utf-8", "replace").strip())
        for f in _CLIENT_FIELD.finditer(region)
    )
