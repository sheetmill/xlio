"""Data validation added to a sheet, as Excel saves it.

Private, behind the writer ``xlio.edit``'s ``Sheet`` will offer (no public name yet; the type
is to become public, and read). What Excel saves (capture ``add_parts``, both platforms): each
validation a ``<dataValidation>`` in ``<dataValidations count>``, attributes in the schema's
order with their defaults left out, ``sqref``, a revision id (``xr:uid``) where the sheet declares
its namespace, ``<formula1>`` and ``<formula2>``; a validation whose formula refers to another
sheet goes, in the same form, to the ``x14:dataValidations`` extension, its formulas in ``xm:f``
and its ranges in ``xm:sqref``. Which formula refers elsewhere is the caller's to say
(``extension``); formulas in file form, never parsed.
"""

from __future__ import annotations

import re
import uuid
from collections.abc import Callable, Sequence
from dataclasses import dataclass
from typing import Literal

from xlio._clear import Box, ref_of

__all__ = ["DataValidation", "prepare"]

EXT_URI = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"
X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
XM = "http://schemas.microsoft.com/office/excel/2006/main"
# The worksheet's children after dataValidations (ECMA-376 Part 1, 18.3.1.99).
AFTER = ("hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks",
         "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing",
         "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls",
         "webPublishItems", "tableParts", "extLst")  # fmt: skip


@dataclass(frozen=True)
class DataValidation:
    """A validation rule, in the file's spellings (``CT_DataValidation``).

    ``show_drop_down`` has the file's sense: true hides a list's arrow. ``extension``: written in
    the Excel 2010 extension, as Excel writes a formula that refers to another sheet.
    """

    type: Literal["none", "whole", "decimal", "list", "date", "time", "textLength", "custom"]
    operator: (
        Literal["between", "notBetween", "equal", "notEqual", "lessThan", "lessThanOrEqual",
                "greaterThan", "greaterThanOrEqual"] | None
    ) = None  # fmt: skip
    formula1: str | None = None
    formula2: str | None = None
    allow_blank: bool = True
    show_drop_down: bool = False
    show_input_message: bool = True
    show_error_message: bool = True
    error_style: Literal["stop", "warning", "information"] = "stop"
    ime_mode: str | None = None
    error_title: str | None = None
    error: str | None = None
    prompt_title: str | None = None
    prompt: str | None = None
    extension: bool = False


def _esc(text: str) -> str:
    return (
        text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")
    )


def _text(text: str) -> str:
    """Element text: quotes stay as they are, as Excel writes a formula's."""
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _attrs(v: DataValidation, sqref: str | None, uid: bool) -> str:
    out = [("type", v.type if v.type != "none" else None),
           ("errorStyle", v.error_style if v.error_style != "stop" else None),
           ("imeMode", v.ime_mode),
           ("operator", v.operator if v.operator not in (None, "between") else None),
           ("allowBlank", "1" if v.allow_blank else None),
           ("showDropDown", "1" if v.show_drop_down else None),
           ("showInputMessage", "1" if v.show_input_message else None),
           ("showErrorMessage", "1" if v.show_error_message else None),
           ("errorTitle", v.error_title), ("error", v.error),
           ("promptTitle", v.prompt_title), ("prompt", v.prompt),
           ("sqref", sqref)]  # fmt: skip
    text = "".join(f' {k}="{_esc(x)}"' for k, x in out if x is not None)
    return text + (f' xr:uid="{{{str(uuid.uuid4()).upper()}}}"' if uid else "")


def _sqref(areas: Sequence[Box]) -> str:
    if not areas:
        raise ValueError("a validation needs a range")
    return " ".join(ref_of(a) for a in areas)


def base_element(p: str, v: DataValidation, areas: Sequence[Box], uid: bool) -> str:
    pairs = (("formula1", v.formula1), ("formula2", v.formula2))
    inner = "".join(f"<{p}{n}>{_text(f)}</{p}{n}>" for n, f in pairs if f is not None)
    return f"<{p}dataValidation{_attrs(v, _sqref(areas), uid)}>{inner}</{p}dataValidation>"


def x14_element(v: DataValidation, areas: Sequence[Box], uid: bool) -> str:
    pairs = (("formula1", v.formula1), ("formula2", v.formula2))
    inner = "".join(
        f"<x14:{n}><xm:f>{_text(f)}</xm:f></x14:{n}>" for n, f in pairs if f is not None
    )
    return (f"<x14:dataValidation{_attrs(v, None, uid)}>{inner}"
            f"<xm:sqref>{_sqref(areas)}</xm:sqref></x14:dataValidation>")  # fmt: skip


def prepare(
    steps: Sequence[tuple[Sequence[Box], DataValidation]], declares_xr: bool
) -> tuple[
    dict[str, Callable[[bytes, bytes], bytes | None]],
    dict[str, tuple[Sequence[str], Callable[[bytes], bytes]]],
]:
    """The hooks and inserts that add ``steps``' validations, each over its areas."""
    base = [(a, v) for a, v in steps if not v.extension]
    ext = [(a, v) for a, v in steps if v.extension]
    hooks: dict[str, Callable[[bytes, bytes], bytes | None]] = {}
    inserts: dict[str, tuple[Sequence[str], Callable[[bytes], bytes]]] = {}
    if base:

        def items(prefix: bytes) -> str:
            return "".join(base_element(prefix.decode(), v, a, declares_xr) for a, v in base)

        def hook(element: bytes, prefix: bytes) -> bytes | None:
            inner = re.sub(rb"^<[^>]*?/>$|^<[^>]*>|</(?:[\w.-]+:)?dataValidations>$", b"", element)
            inner += items(prefix).encode()
            n = len(re.findall(rb"<(?:[\w.-]+:)?dataValidation\b", inner))
            return (
                b"<"
                + prefix
                + b'dataValidations count="%d">' % n
                + inner
                + (b"</" + prefix + b"dataValidations>")
            )

        def insert(prefix: bytes) -> bytes:
            p = prefix.decode()
            return (f'<{p}dataValidations count="{len(base)}">{items(prefix)}'
                    f"</{p}dataValidations>").encode()  # fmt: skip

        hooks["dataValidations"] = hook
        inserts["dataValidations"] = (AFTER, insert)
    if ext:
        body = "".join(x14_element(v, a, declares_xr) for a, v in ext)
        whole = (f'<ext uri="{EXT_URI}" xmlns:x14="{X14}"><x14:dataValidations count="{len(ext)}" '
                 f'xmlns:xm="{XM}">{body}</x14:dataValidations></ext>')  # fmt: skip

        def ext_hook(element: bytes, prefix: bytes) -> bytes | None:
            if EXT_URI.encode() in element:
                raise ValueError("the sheet holds validations in its extension already: not merged")
            close = element.rindex(b"</")
            return element[:close] + whole.encode() + element[close:]

        def ext_insert(prefix: bytes) -> bytes:
            p = prefix.decode()
            return f"<{p}extLst>{whole}</{p}extLst>".encode()

        hooks["extLst"] = ext_hook
        inserts["extLst"] = ((), ext_insert)
    return hooks, inserts
