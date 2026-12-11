"""Data validation rules: the sheet's ``dataValidations`` and the Excel 2010 extension's.

A rule whose formula refers to another sheet is written by Excel 2010 and later in the sheet's
``extLst``, under the extension URI :data:`EXT_DATA_VALIDATIONS`, its formulas in ``xm:f`` and its
ranges in ``xm:sqref`` (capture ``add_parts``, both platforms); the others in
``dataValidations``. Both are read here, in file order, the base rules first. What a rule's
formulas mean is the consumer's.
"""

from __future__ import annotations

import xml.etree.ElementTree as ET
from collections.abc import Sequence
from dataclasses import dataclass, field
from typing import Literal

from xlio._cells import xstring
from xlio._types import choice, flag, local

__all__ = [
    "EXT_DATA_VALIDATIONS",
    "DataValidation",
    "ValidationOperator",
    "ValidationType",
    "read_data_validations",
]

EXT_DATA_VALIDATIONS = "{CCE6A557-97BC-4b89-ADB6-D9C93CAAB3DF}"
ValidationType = Literal["none", "whole", "decimal", "list", "date", "time", "textLength", "custom"]
_TYPES: tuple[ValidationType, ...] = ValidationType.__args__  # type: ignore[attr-defined]
ValidationOperator = Literal[
    "between", "notBetween", "equal", "notEqual", "lessThan", "lessThanOrEqual", "greaterThan",
    "greaterThanOrEqual",
]  # fmt: skip
_OPERATORS: tuple[ValidationOperator, ...] = ValidationOperator.__args__  # type: ignore[attr-defined]
ErrorStyle = Literal["stop", "warning", "information"]
_STYLES: tuple[ErrorStyle, ...] = ErrorStyle.__args__  # type: ignore[attr-defined]
ImeMode = Literal[
    "noControl", "off", "on", "disabled", "hiragana", "fullKatakana", "halfKatakana",
    "fullAlpha", "halfAlpha", "fullHangul", "halfHangul",
]  # fmt: skip
_IME: tuple[ImeMode, ...] = ImeMode.__args__  # type: ignore[attr-defined]


@dataclass(frozen=True, slots=True)
class DataValidation:
    """A data validation rule (``dataValidation``), in the file's spellings.

    Read from a sheet (:attr:`xlio.Sheet.data_validations`), every field is as written; made to
    add one (``xlio.edit.Sheet.add_data_validation``), the defaults are those of Excel's Data
    Validation dialog: blanks allowed, the input and error messages shown.

    Attributes:
        type: What the cells take; ``None`` when written as none of the eight (``source`` has
            it). Absent, it is ``"none"``.
        operator: How ``formula1`` and ``formula2`` bound the value, or ``None`` when absent
            (``"between"`` then) or none of the eight.
        formula1: The first formula, in file form without ``=``, or ``None``. A list of values
            is a quoted text (``'"Open,Closed"'``).
        formula2: The second formula (``between`` and ``notBetween``), or ``None``.
        allow_blank: An empty cell passes.
        show_drop_down: The file's sense: true *hides* a list's arrow.
        show_input_message: The prompt shows when a cell is selected.
        show_error_message: The error alert shows when a value fails.
        error_style: ``stop``, ``warning`` or ``information``.
        ime_mode: The input method's mode, or ``None`` when absent or none of the eleven.
        error_title: The error alert's title, or ``None``.
        error: The error alert's text, or ``None``.
        prompt_title: The prompt's title, or ``None``.
        prompt: The prompt's text, or ``None``.
        sqref: The ranges, space-separated, as written; ignored when the rule is added (the
            ranges are the call's).
        extension: The rule is in the sheet's Excel 2010 extension, as Excel writes a rule whose
            formula refers to another sheet.
        source: The element as written.
    """

    type: ValidationType | None
    operator: ValidationOperator | None = None
    formula1: str | None = None
    formula2: str | None = None
    allow_blank: bool = True
    show_drop_down: bool = False
    show_input_message: bool = True
    show_error_message: bool = True
    error_style: ErrorStyle = "stop"
    ime_mode: ImeMode | None = None
    error_title: str | None = None
    error: str | None = None
    prompt_title: str | None = None
    prompt: str | None = None
    sqref: str = ""
    extension: bool = False
    source: ET.Element | None = field(default=None, compare=False, repr=False)


def _formula(element: ET.Element, name: str, extension: bool) -> str | None:
    found = next((c for c in element if local(c.tag) == name), None)
    if found is None:
        return None
    if extension:
        f = next((c for c in found if local(c.tag) == "f"), None)
        return (f.text or "") if f is not None else None
    return found.text or ""


def _read(element: ET.Element, extension: bool) -> DataValidation:
    get = element.get
    kind = get("type")
    operator = get("operator")
    ime = get("imeMode")
    if extension:
        sq = next((c for c in element if local(c.tag) == "sqref"), None)
        sqref = (sq.text or "") if sq is not None else ""
    else:
        sqref = get("sqref", "")
    return DataValidation(
        "none" if kind is None else (choice(kind, _TYPES, "none") if kind in _TYPES else None),
        choice(operator, _OPERATORS, "between") if operator in _OPERATORS else None,
        _formula(element, "formula1", extension),
        _formula(element, "formula2", extension),
        flag(get("allowBlank"), False),
        flag(get("showDropDown"), False),
        flag(get("showInputMessage"), False),
        flag(get("showErrorMessage"), False),
        choice(get("errorStyle"), _STYLES, "stop"),
        choice(ime, _IME, "noControl") if ime in _IME else None,
        xstring(get("errorTitle")),
        xstring(get("error")),
        xstring(get("promptTitle")),
        xstring(get("prompt")),
        sqref,
        extension,
        element,
    )


def read_data_validations(
    blocks: Sequence[ET.Element], extensions: Sequence[tuple[str, ET.Element]]
) -> tuple[DataValidation, ...]:
    """The rules of ``dataValidations`` elements, then those of the extension's entries.

    ``extensions``: the sheet's ``extLst`` entries as (URI, element); only those under
    :data:`EXT_DATA_VALIDATIONS`, compared exactly, are read.
    """
    out = [_read(v, False) for block in blocks for v in block if local(v.tag) == "dataValidation"]
    for uri, ext in extensions:
        if uri != EXT_DATA_VALIDATIONS:
            continue
        for block in ext:
            if local(block.tag) != "dataValidations":
                continue
            out.extend(_read(v, True) for v in block if local(v.tag) == "dataValidation")
    return tuple(out)
