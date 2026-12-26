"""Form controls: a sheet's ``<controls>`` entries and their ``ctrlProps`` parts.

Excel keeps two copies of a form control: the VML shape (``x:ClientData``) and,
from Excel 2010, a ``ctrlProps`` part with an entry in the sheet's ``<controls>``. Both are read
(the VML copy is :class:`VmlShape`); which one Excel takes where they disagree is the consumer's
to decide. Values are as the file stores them, numbers typed; each field is named after the
attribute or element it reads, in snake case, so that a reader can look it up.
"""

from __future__ import annotations

import xml.etree.ElementTree as ET
from collections.abc import Callable, Mapping
from dataclasses import dataclass, field

from xlio._drawing import Anchor, _marker
from xlio._types import flag, integer, local


@dataclass(frozen=True, slots=True)
class FormControl:
    """A form control's properties (a ``ctrlProps`` part's ``formControlPr``).

    Each field is the attribute of the same name (``fmla_link`` is ``fmlaLink``), as stored, or
    ``None`` when absent; integers and flags typed.

    Attributes:
        object_type: ``Button``, ``CheckBox``, ``Drop``, ``GBox``, ``Label``, ``List``,
            ``Radio``, ``Scroll``, ``Spin``, ``EditBox``, ``Dialog``, ...
        checked: ``Checked``, ``Unchecked`` or ``Mixed``.
        first_button: The first option button of its group.
        sel: The selected item, 1-based.
        sel_type: ``single``, ``multi`` or ``extended``.
        multi_sel: A multiple selection list box's selected items, as stored.
        val: The value of a spinner or scroll bar.
        min: Its minimum.
        max: Its maximum.
        inc: Its step.
        page: A scroll bar's page step.
        dx: The width of a scroll bar or a drop-down's arrow, as stored.
        horiz: A horizontal scroll bar.
        drop_lines: The lines a drop-down shows.
        drop_style: ``combo``, ``comboedit`` or ``simple``.
        fmla_link: The linked cell, as stored (``$A$1``).
        fmla_range: The range a list or drop-down shows.
        fmla_group: A group box's cell.
        no_three_d: Drawn flat.
        text_h_align: The caption's horizontal alignment.
        text_v_align: The caption's vertical alignment.
        lock_text: The caption is locked.
        item_lst: The items of ``itemLst``, each ``item``'s ``val``, in order.
        part: The ``ctrlProps`` part's name.
        source: The ``formControlPr`` element.
    """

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
    horiz: bool | None = None
    drop_lines: int | None = None
    drop_style: str | None = None
    fmla_link: str | None = None
    fmla_range: str | None = None
    fmla_group: str | None = None
    no_three_d: bool | None = None
    text_h_align: str | None = None
    text_v_align: str | None = None
    lock_text: bool | None = None
    item_lst: tuple[str, ...] = ()
    part: str = ""
    source: ET.Element | None = field(default=None, compare=False, repr=False)


def _optional_flag(element: ET.Element, name: str) -> bool | None:
    text = element.get(name)
    return None if text is None else flag(text, False)


def read_form_control(root: ET.Element, part: str) -> FormControl:
    """A ``ctrlProps`` part's ``formControlPr``."""
    get = root.get
    listed = next((c for c in root if local(c.tag) == "itemLst"), None)
    return FormControl(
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
class Control:
    """An entry of the sheet's ``<controls>``: a form control's place and its properties.

    Attributes:
        shape_id: ``shapeId``: the VML shape whose ``id`` is ``_x0000_s`` and this number.
        name: ``name``, or ``None``.
        relationship_id: ``r:id``, the relationship to its ``ctrlProps`` part, or ``None``.
        part: That part's name, or ``None`` when the relationship names none in the package.
        properties: That part's properties, or ``None``.
        anchor: Its box (``controlPr``'s ``anchor``: a two-cell anchor), or ``None``.
        move_with_cells: The anchor's ``moveWithCells``, or ``None`` when absent.
        size_with_cells: The anchor's ``sizeWithCells``, or ``None`` when absent.
        macro: ``controlPr``'s ``macro``, or ``None`` when absent or empty.
        alt_text: ``altText``, or ``None``.
        print: ``print``, or ``None`` when absent.
        locked: ``locked``, or ``None`` when absent.
        disabled: ``disabled``, or ``None`` when absent.
        source: The ``control`` element.
    """

    shape_id: int | None
    name: str | None
    relationship_id: str | None
    part: str | None
    properties: FormControl | None = None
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


def read_controls(
    controls: ET.Element,
    targets: Mapping[str, str | None],
    read: Callable[[str], FormControl | None],
) -> tuple[Control, ...]:
    """A ``<controls>`` element's entries, each ``mc:AlternateContent`` taken at its choice.

    Args:
        controls: The ``<controls>`` element.
        targets: Relationship id → the part it names (a ``ctrlProps`` part), or ``None``.
        read: A part's form control properties, or ``None`` when it is not in the package.
    """
    out = []
    for entry in _entries(controls):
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
            Control(
                integer(entry.get("shapeId")),
                entry.get("name"),
                rid,
                part := (targets.get(rid) if rid is not None else None),
                read(part) if part is not None else None,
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


def _entries(controls: ET.Element) -> list[ET.Element]:
    """The ``<control>`` elements, each from its ``mc:AlternateContent``'s choice."""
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
    return entries


def lost_row(controls: ET.Element) -> str | None:
    """The name of the first control whose place names no row at a corner; ``None`` when all do."""
    for entry in _entries(controls):
        for anchor in (a for pr in entry for a in pr if local(a.tag) == "anchor"):
            for corner in anchor:
                if local(corner.tag) in ("from", "to") and not any(
                    local(c.tag) == "row" for c in corner
                ):
                    return entry.get("name") or ""
    return None
