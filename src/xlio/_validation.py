"""Data validation added to a sheet, as Excel saves it.

Behind ``xlio.edit.Sheet.add_data_validation``. What Excel saves (capture ``add_parts``, both
platforms): each validation a ``<dataValidation>`` in ``<dataValidations count>``, attributes in
the schema's order with their defaults left out, ``sqref``, a revision id (``xr:uid``) where the
sheet declares its namespace, ``<formula1>`` and ``<formula2>``; a validation whose formula refers
to another sheet goes, in the same form, to the ``x14:dataValidations`` extension, its formulas in
``xm:f`` and its ranges in ``xm:sqref``. Which formula refers elsewhere is the caller's to say
(``extension``); formulas in file form, never parsed. A sheet's validations already in the
extension keep their place, the new ones after them.
"""

from __future__ import annotations

import re
import uuid
from collections.abc import Callable, Sequence

from xlio._clear import Box, ref_of
from xlio._datavalidation import EXT_DATA_VALIDATIONS, DataValidation
from xlio._extlist import add_entry, entry_span

__all__ = ["prepare"]

EXT_URI = EXT_DATA_VALIDATIONS
X14 = "http://schemas.microsoft.com/office/spreadsheetml/2009/9/main"
XM = "http://schemas.microsoft.com/office/excel/2006/main"
# The worksheet's children after dataValidations (ECMA-376 Part 1, 18.3.1.99).
AFTER = ("hyperlinks", "printOptions", "pageMargins", "pageSetup", "headerFooter", "rowBreaks",
         "colBreaks", "customProperties", "cellWatches", "ignoredErrors", "smartTags", "drawing",
         "legacyDrawing", "legacyDrawingHF", "drawingHF", "picture", "oleObjects", "controls",
         "webPublishItems", "tableParts", "extLst")  # fmt: skip


def _esc(text: str) -> str:
    return (
        text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")
    )


def _text(text: str) -> str:
    """Element text: quotes stay as they are, as Excel writes a formula's."""
    return text.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


def _attrs(v: DataValidation, sqref: str | None, uid: bool) -> str:
    if v.type is None:
        raise ValueError("a validation needs a type")
    out = [("type", v.type if v.type != "none" else None),
           ("errorStyle", v.error_style if v.error_style != "stop" else None),
           ("imeMode", v.ime_mode if v.ime_mode != "noControl" else None),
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
        body = "".join(x14_element(v, a, declares_xr) for a, v in ext).encode()

        def ext_hook(element: bytes, prefix: bytes) -> bytes | None:
            span = entry_span(element, EXT_URI)
            if span is None:
                whole = (
                    (
                        f'<{prefix.decode()}ext uri="{EXT_URI}" xmlns:x14="{X14}">'
                        f'<x14:dataValidations count="{len(ext)}" xmlns:xm="{XM}">'
                    ).encode()
                    + body
                    + (b"</x14:dataValidations></" + prefix + b"ext>")
                )
                return add_entry(element, prefix, EXT_URI, whole)
            start, end = span
            entry = element[start:end]
            named = (f'xmlns:x14="{X14}"'.encode(), f'xmlns:xm="{XM}"'.encode())
            if any(n not in entry for n in named):
                raise ValueError("the sheet's validation extension names its namespaces otherwise")
            block = re.search(rb"<x14:dataValidations\b[^>]*?(/>|>)", entry)
            close = entry.rfind(b"</x14:dataValidations>")
            if block is None or block[1] == b"/>" or close < 0:
                raise ValueError("the sheet's validation extension is not as Excel writes it")
            inner = entry[block.end() : close] + body
            n = len(re.findall(rb"<x14:dataValidation\b", inner))
            opening, counted = re.subn(rb'\scount="\d*"', b' count="%d"' % n, block[0], count=1)
            if not counted:
                opening = block[0].replace(
                    b"<x14:dataValidations", b'<x14:dataValidations count="%d"' % n, 1
                )
            grown = entry[: block.start()] + opening + inner + entry[close:]
            return element[:start] + grown + element[end:]

        def ext_insert(prefix: bytes) -> bytes:
            out = ext_hook(b"", prefix)
            assert out is not None
            return out

        hooks["extLst"] = ext_hook
        inserts["extLst"] = ((), ext_insert)
    return hooks, inserts
