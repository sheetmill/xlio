"""A named cell style applied to a cell's format, as Excel's Cell Styles gallery applies it.

What Excel does (captures ``cell_styles`` and ``cell_style_defs``, both platforms): the cell's
format takes the parts the style includes (its style format's apply flags not ``"0"``) from the
style's format and keeps its own for the rest, an apply flag set on each part whose record
differs from the style's, its ``xfId`` the style's; a link gives its cell the Hyperlink style,
which includes the font alone. A built-in style the workbook lacks is added: its font, fill,
border and number format records, its style format (``cellStyleXfs``) and its ``cellStyle``, the
list kept in name order. Its font is the Normal font's record for the styles that leave the font
alone (Note, Comma, Currency, Percent and their [0] forms), the Normal font underlined in theme
color 10 for Hyperlink, else the style's own in the theme's minor font (major for Title) at its
size for the platform; a font identical to the Normal font is a record of its own, one identical
to another is reused. The definitions are ``_builtin_styles``, generated from the captures.

Excel orders the added records at its save (the newest style format first after Normal's); here
they are appended, so the indexes differ from Excel's while every cell's format is Excel's.
"""

from __future__ import annotations

import re
from typing import Literal

from xlio._builtin_styles import STYLES
from xlio._restyle import _ATTR, _XF_ORDER, Change, StylesEdit, _escape, _unescape
from xlio._types import Color

__all__ = ["style_format"]

_PARTS = (("applyNumberFormat", "numFmtId"), ("applyFont", "fontId"), ("applyFill", "fillId"),
          ("applyBorder", "borderId"), ("applyAlignment", "alignment"),
          ("applyProtection", "protection"))  # fmt: skip
_CHILD = re.compile(r"<(alignment|protection)\b[^>]*/>|<(alignment|protection)\b.*?</\2>", re.S)


def _xf(record: str) -> tuple[dict[str, str], dict[str, str]]:
    """An ``xf``'s attributes and its ``alignment`` and ``protection`` children."""
    head = re.match(r"<xf\b([^>]*?)/?>", record)
    assert head is not None
    children = {m[1] or m[2]: m[0] for m in _CHILD.finditer(record)}
    return dict(_ATTR.findall(head[1])), children


def _font(edit: StylesEdit, spec: object, size: str | None, fonts: tuple[str, str]) -> int:
    if spec == "hyperlink":
        return edit._font(0, Change(underline="single", color=Color(theme=10)))
    if spec == "normal":
        record = edit.records["fonts"][0]
    else:
        assert isinstance(spec, tuple)
        assert size is not None
        template, scheme = spec
        name = fonts[1] if scheme == "major" else fonts[0]
        record = template.replace("<sz/>", f'<sz val="{size}"/>').replace(
            "<name/>", f'<name val="{_escape(name)}"/>'
        )
    return edit._index("fonts", record, start=1)


def _add_builtin(
    edit: StylesEdit, name: str, platform: Literal["windows", "mac"], fonts: tuple[str, str]
) -> int:
    """Add the built-in style ``name`` as Excel adds it; the index of its style format."""
    spec = STYLES[name]
    if platform == "mac" and not spec["mac"]:
        raise ValueError(f"the cell style {name!r} is not yet in the captures for Excel for Mac")
    sizes = spec["sizes"]
    font = _font(edit, spec["font"], sizes[platform] or sizes["windows"], fonts)
    fill = edit._index("fills", spec["fill"], start=2) if spec["fill"] else 0
    border = edit._index("borders", spec["border"], start=1) if spec["border"] else 0
    number = spec["number_format"][0]
    if number:
        edit.builtin(number)
    flags = "".join(f' {k}="{v}"' for k, v in spec["flags"])
    head = f'<xf numFmtId="{number}" fontId="{font}" fillId="{fill}" borderId="{border}"{flags}'
    record = f"{head}>{spec['alignment']}</xf>" if spec["alignment"] else f"{head}/>"
    xfs = edit.records["cellStyleXfs"]
    xfs.append(record)
    edit._added["cellStyleXfs"].append(record)
    index = len(xfs) - 1
    edit._index(
        "cellStyles",
        f'<cellStyle name="{_escape(name)}" xfId="{index}" builtinId="{spec["builtin_id"]}"/>',
    )
    edit._sorted.add("cellStyles")
    return index


def _style_index(
    edit: StylesEdit, name: str, platform: Literal["windows", "mac"], fonts: tuple[str, str]
) -> int:
    wanted = name.casefold()
    for record in edit.records["cellStyles"]:
        attrs = dict(_ATTR.findall(record))
        if _unescape(attrs.get("name", "")).casefold() == wanted:
            return int(attrs.get("xfId", "0"))
    builtin = next((n for n in STYLES if n.casefold() == wanted), None)
    if builtin is None:
        raise KeyError(f"no cell style {name!r} in the workbook or among Excel's built-in ones")
    return _add_builtin(edit, builtin, platform, fonts)


def style_format(
    edit: StylesEdit,
    base: int,
    name: str,
    platform: Literal["windows", "mac"],
    fonts: tuple[str, str],
) -> int:
    """The cell format of a cell in format ``base`` with the named style applied.

    ``fonts`` are the theme's minor and major Latin typefaces.
    """
    index = _style_index(edit, name, platform, fonts)
    style_attrs, style_children = _xf(edit.records["cellStyleXfs"][index])
    xfs = edit.records["cellXfs"]
    attrs, children = _xf(xfs[base] if base < len(xfs) else xfs[0])
    attrs = {k: v for k, v in attrs.items() if not k.startswith("apply")}
    for flag, part in _PARTS:
        included = style_attrs.get(flag) != "0"
        if part in ("alignment", "protection"):
            if included:
                children.pop(part, None)
                if part in style_children:
                    children[part] = style_children[part]
            if children.get(part) != style_children.get(part):
                attrs[flag] = "1"
            continue
        if included:
            attrs[part] = style_attrs.get(part, "0")
        if attrs.get(part, "0") != style_attrs.get(part, "0"):
            attrs[flag] = "1"
    attrs["xfId"] = str(index)
    ordered = [k for k in _XF_ORDER if k in attrs] + [k for k in attrs if k not in _XF_ORDER]
    start = "<xf" + "".join(f' {k}="{attrs[k]}"' for k in ordered)
    body = "".join(children[k] for k in ("alignment", "protection") if k in children)
    return edit._index("cellXfs", start + (f">{body}</xf>" if body else "/>"))
