"""The workbook: sheets, defined names, the date system, calculation settings."""

from __future__ import annotations

import os
import posixpath
import re
import xml.parsers.expat
from collections.abc import Iterator
from dataclasses import dataclass
from types import TracebackType
from typing import Any, BinaryIO

from xlio._cells import Cell, read_cells, read_shared_strings
from xlio._errors import ErrorCode
from xlio._formulas import FormulaCell, NotPlainError, read_formulas, scan_formulas
from xlio._package import Package, PackageError, ReadLimits
from xlio._rich import RichString, read_rich_strings
from xlio._types import bounded_int

__all__ = ["Book", "CalcProperties", "DefinedName", "SheetInfo"]

_MAINS = (
    "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}",
    "{http://purl.oclc.org/ooxml/spreadsheetml/main}",
)
_RELS = (
    "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}",
    "{http://purl.oclc.org/ooxml/officeDocument/relationships}",
)
_TRUE = ("1", "true")
# Rich-value error types and the error Excel holds for each while the workbook is open: the text
# it shows and its ERROR.TYPE (capture error_kinds, the same on both platforms; any subType but
# for 18). errorType 14 shows #CALC! with ERROR.TYPE 15, not 14 as 13 does; when Excel saves
# the file it writes such a cell as the number 0, its rich value dropped (capture errors reads
# such a copy). The errorType is the integer its text reads as, spaces around it, a + and
# leading zeros allowed (" 3", "03", "+3" are 3); any other number, and a text that is not an
# integer ("3.0", "1e1", "x", nothing), shows #VALUE! with ERROR.TYPE 1. Excel refuses a file
# with 7, 17 or 21 (capture errors for 7 and 17, error_kinds for 21).
_VALUE_1 = ErrorCode("#VALUE!", 1)
_RICH_ERRORS = {
    2: ErrorCode.VALUE, 3: ErrorCode.REF, 4: ErrorCode.NAME, 6: ErrorCode.NA,
    8: ErrorCode.SPILL, 9: ErrorCode.CONNECT, 10: ErrorCode.BLOCKED, 11: ErrorCode.UNKNOWN,
    12: ErrorCode.FIELD, 13: ErrorCode.CALC, 14: ErrorCode("#CALC!", 15), 15: ErrorCode.BUSY,
    16: ErrorCode("#VALUE!", 17), 18: ErrorCode("#UNKNOWN!", 19), 19: ErrorCode.TIMEOUT,
}  # fmt: skip
_REFUSED_ERROR_TYPES = frozenset({7, 17, 21})
# errorType 18 with subType 1 is how Excel saves #PYTHON!, and shows it so when it opens the file
# (capture errors_saved); with another subType it shows #UNKNOWN!, ERROR.TYPE 19 (capture
# error_kinds). The subType is read as the errorType is.
_INTEGER = re.compile(r"\+?(\d+)")


def _rich_number(text: str | None) -> int | None:
    """The integer a rich value's ``errorType`` or ``subType`` text reads as, or ``None``."""
    m = _INTEGER.fullmatch((text or "").strip(" \t\n\r"))
    return int(m.group(1)) if m else None


CELL_KINDS = frozenset({"worksheet", "xlMacrosheet", "xlIntlMacrosheet"})
"""The relationship types of sheets that hold cells: worksheets and macro sheets."""


@dataclass(frozen=True, slots=True)
class SheetInfo:
    """A sheet: name, part, ``visible``/``hidden``/``veryHidden``, and its kind.

    ``kind`` is the last segment of the relationship type: ``worksheet``, ``chartsheet``,
    ``dialogsheet``, ``xlMacrosheet`` or ``xlIntlMacrosheet``; worksheets and macro sheets have
    cells to read (:data:`CELL_KINDS`).
    """

    name: str
    part: str
    state: str
    kind: str
    position: int = 0
    """Its place in ``<sheets>`` as written, 0-based: what ``localSheetId`` and ``activeTab``
    count, a sheet without a part included."""


@dataclass(frozen=True, slots=True)
class DefinedName:
    """A defined name: its text (a formula, file form), scope, hidden.

    ``sheet`` is ``localSheetId`` as written: the sheet's place in ``<sheets>``, a sheet without a
    part counted (``Sheet.position``), or ``None`` for a name of the workbook.
    """

    name: str
    text: str
    sheet: int | None
    hidden: bool


@dataclass(frozen=True, slots=True)
class CalcProperties:
    """``<calcPr>`` as written; ``None`` where the file leaves an attribute out."""

    calc_id: int | None = None
    full_calc_on_load: bool = False
    calc_mode: str | None = None
    iterate: bool = False
    iterate_count: int | None = None
    iterate_delta: float | None = None
    full_precision: bool = True
    """``fullPrecision``: ``False`` where the file turns full precision off
    (``fullPrecision="0"``), the setting Excel's options call "Set precision as displayed";
    ``True`` when the attribute is absent."""


def _find(element: object, local: str) -> list[object]:
    return [e for ns in _MAINS for e in element.iter(ns + local)]  # type: ignore[attr-defined]


def _local(element: object, local: str) -> list[Any]:
    """Descendants with this local name, in any namespace."""
    return [
        e
        for e in element.iter()  # type: ignore[attr-defined]
        if isinstance(e.tag, str) and e.tag.rpartition("}")[2] == local
    ]


def _attr(element: object, local: str) -> str | None:
    for ns in _RELS:
        value = element.get(ns + local)  # type: ignore[attr-defined]
        if value is not None:
            return str(value)
    return None


def _main_part(package: Package) -> str:
    """The workbook part, by the package's own relationships."""
    for kind, target, external in package.relationships("").values():
        if kind.endswith("/officeDocument") and not external:
            if target not in package.names:
                break
            return target
    raise PackageError("the package has no workbook part")


class Book:
    """An xlsx workbook opened for reading. Use as a context manager, or ``close`` it."""

    def __init__(
        self,
        source: str | os.PathLike[str] | BinaryIO,
        limits: ReadLimits | None = None,
        *,
        binary: bool = False,
    ) -> None:
        """``binary``: a binary workbook (``.xlsb``) is read, converted; else it is refused."""
        self._package = Package(source, limits or ReadLimits())
        self._binary = binary
        try:
            self._load()
        except BaseException:
            self._package.close()
            raise
        self._strings: list[str] | None = None
        self._rich: list[RichString] | None = None

    def __enter__(self) -> Book:
        return self

    def __exit__(
        self,
        exc_type: type[BaseException] | None,
        exc: BaseException | None,
        traceback: TracebackType | None,
    ) -> None:
        self.close()

    def close(self) -> None:
        """Close the file."""
        self._package.close()

    @property
    def package(self) -> Package:
        """The package, for the writer."""
        return self._package

    def _load(self) -> None:
        package = self._package
        workbook = _main_part(package)
        if workbook.lower().endswith(".bin"):
            if not self._binary:
                raise PackageError(
                    "a binary workbook (.xlsb), which xlio reads (xlio.open) and does not change"
                )
            from xlio._binary._xlsb import BinaryPackage

            package = self._package = BinaryPackage(package, workbook)
            workbook = _main_part(package)
        self.workbook_part = workbook
        rels = package.relationships(workbook)
        root = package.xml(workbook)
        self.root = root
        """The workbook part's element tree."""
        self.sheets: list[SheetInfo] = []
        for position, sheet in enumerate(_find(root, "sheet")):
            rel = rels.get(_attr(sheet, "id") or "")
            if rel is None:
                continue
            kind = rel[0].rsplit("/", 1)[-1]
            self.sheets.append(
                SheetInfo(
                    sheet.get("name", ""),  # type: ignore[attr-defined]
                    rel[1],
                    sheet.get("state", "visible"),  # type: ignore[attr-defined]
                    kind,
                    position,
                )
            )
        views = _find(root, "workbookView")
        tab = views[0].get("activeTab", "0") if views else "0"  # type: ignore[attr-defined]
        self.active_tab = bounded_int(tab) if tab.isdigit() and tab.isascii() else 0
        """The sheet the workbook opens on (``workbookView activeTab``), 0-based."""
        props = _find(root, "workbookPr")
        self.date1904 = bool(props) and props[0].get("date1904", "0") in _TRUE  # type: ignore[attr-defined]
        calc = _find(root, "calcPr")
        self.calc = _calc(calc[0]) if calc else CalcProperties()
        self.defined_names: list[DefinedName] = []
        for dn in _find(root, "definedName"):
            local = dn.get("localSheetId")  # type: ignore[attr-defined]
            self.defined_names.append(
                DefinedName(
                    dn.get("name", ""),  # type: ignore[attr-defined]
                    dn.text or "",  # type: ignore[attr-defined]
                    _integer(local, "localSheetId") if local is not None else None,
                    dn.get("hidden", "0") in _TRUE,  # type: ignore[attr-defined]
                )
            )
        self._strings_part = next(
            (t for typ, t, ext in rels.values() if typ.endswith("/sharedStrings") and not ext),
            None,
        )
        self.dynamic_cm: frozenset[int] = frozenset()
        """The ``cm`` values that mark a dynamic-array formula (metadata type ``XLDAPR``)."""
        self.metadata_counts = (0, 0)  # the cellMetadata and valueMetadata entries
        self.value_rich: dict[int, int] = {}  # vm -> the rich value's index (XLRICHVALUE)
        self.value_errors: dict[int, ErrorCode] = {}
        """``vm`` value -> what a rich value stands for, for a cell that caches ``#VALUE!``: an
        error (``#SPILL!``)."""
        meta = next(
            (t for typ, t, ext in rels.values() if typ.endswith("/sheetMetadata") and not ext),
            None,
        )
        if meta is not None and meta in package.names:
            self._metadata(meta, rels)
        self.external_links = [
            t for typ, t, ext in rels.values() if typ.endswith("/externalLink") and not ext
        ]

    def _metadata(self, part: str, rels: dict[str, tuple[str, str, bool]]) -> None:
        """The dynamic-array and rich-value metadata.

        As Excel writes it (captured by xlrecalc: https://github.com/sheetmill/xlrecalc/blob/main/tests/captures/arrays.tsv).
        """
        root = self._package.xml(part)
        types = [t.get("name", "") for t in _local(root, "metadataType")]
        future: dict[str, list[object]] = {}
        for fm in _local(root, "futureMetadata"):
            future[fm.get("name", "")] = list(_local(fm, "bk"))

        def entries(block: str) -> list[tuple[str, int]]:
            out = []
            for container in _local(root, block):
                for bk in _local(container, "bk"):
                    rc = next(iter(_local(bk, "rc")), None)
                    if rc is None:
                        out.append(("", 0))
                        continue
                    t = _int_or(rc.get("t", "0"), 0)
                    v = _int_or(rc.get("v", "0"), -1)
                    out.append((types[t - 1] if 0 < t <= len(types) else "", v))
            return out

        cell_entries, value_entries = entries("cellMetadata"), entries("valueMetadata")
        self.metadata_counts = (len(cell_entries), len(value_entries))
        dynamic = set()
        for k, (name, v) in enumerate(cell_entries, 1):
            blocks = future.get(name, [])
            if name == "XLDAPR" and 0 <= v < len(blocks):
                props = next(iter(_local(blocks[v], "dynamicArrayProperties")), None)
                if props is not None and props.get("fDynamic", "0") in _TRUE:
                    dynamic.add(k)
        self.dynamic_cm = frozenset(dynamic)
        values = self._rich_errors(rels)
        for k, (name, v) in enumerate(value_entries, 1):
            blocks = future.get(name, [])
            if name == "XLRICHVALUE" and 0 <= v < len(blocks):
                rvb = next(iter(_local(blocks[v], "rvb")), None)
                if rvb is not None:
                    index = _int_or(rvb.get("i", "-1"), -1)
                    if index >= 0:
                        self.value_rich[k] = index
                    error = values.get(index)
                    if error is not None:
                        self.value_errors[k] = error

    def _rich_errors(self, rels: dict[str, tuple[str, str, bool]]) -> dict[int, ErrorCode]:
        """Rich value index -> the error Excel holds for it, for the error types captured."""
        parts = {typ.rsplit("/", 1)[-1].lower(): t for typ, t, ext in rels.values() if not ext}
        values_part = parts.get("rdrichvalue")
        structures_part = parts.get("rdrichvaluestructure")
        if values_part not in self._package.names or structures_part not in self._package.names:
            return {}
        assert values_part is not None
        assert structures_part is not None
        structures = []
        for st in _local(self._package.xml(structures_part), "s"):
            keys = [k.get("n", "") for k in _local(st, "k")]
            structures.append((st.get("t", ""), keys))
        out = {}
        for i, rv in enumerate(_local(self._package.xml(values_part), "rv")):
            s = _int_or(rv.get("s", "-1"), -1)
            if not 0 <= s < len(structures) or structures[s][0] != "_error":
                continue
            fields = dict(zip(structures[s][1], (v.text for v in _local(rv, "v")), strict=False))
            error_type = _rich_number(fields.get("errorType"))
            if error_type in _REFUSED_ERROR_TYPES:
                raise PackageError(f"{values_part}: a rich value of errorType {error_type}, "
                                   "which Excel refuses")  # fmt: skip
            code = _RICH_ERRORS.get(error_type, _VALUE_1) if error_type is not None else _VALUE_1
            if error_type == 18 and _rich_number(fields.get("subType")) == 1:
                code = ErrorCode.PYTHON
            out[i] = code
        return out

    @property
    def strings_part(self) -> str | None:
        """The shared-strings part, or ``None`` when the workbook has none."""
        return self._strings_part

    @property
    def shared_strings(self) -> list[str]:
        """The shared string table, read once."""
        if self._strings is None:
            part = self._strings_part
            if part is None or part not in self._package.names:
                self._strings = []
            else:
                with self._package.part(part) as f:
                    try:
                        self._strings = read_shared_strings(f)
                    except xml.parsers.expat.ExpatError as exc:
                        raise PackageError(f"{part}: {exc}") from exc
        return self._strings

    @property
    def rich_strings(self) -> list[RichString]:
        """The shared string table with runs and phonetic guides, read once."""
        if self._rich is None:
            part = self._strings_part
            if part is None or part not in self._package.names:
                self._rich = []
            else:
                with self._package.part(part) as f:
                    self._rich = read_rich_strings(f, part)
        return self._rich

    def sheet(self, name: str) -> SheetInfo:
        """The sheet with this name (Excel compares sheet names without case)."""
        folded = name.casefold()
        for sheet in self.sheets:
            if sheet.name.casefold() == folded:
                return sheet
        raise KeyError(f"no sheet named {name!r}")

    def sheet_part(self, info: SheetInfo) -> BinaryIO:
        """A sheet's part for streaming.

        Raises:
            PackageError: The workbook names the sheet, but the package has no part for it.
        """
        if info.part not in self._package.names:
            raise PackageError(f"{info.part}: the workbook names sheet {info.name!r}, but the "
                               "package has no such part")  # fmt: skip
        return self._package.part(info.part)

    def cells(
        self,
        sheet: str | SheetInfo,
        rich_strings: list[RichString] | None = None,
        **options: Any,
    ) -> Iterator[Cell]:
        """A worksheet's or macro sheet's cells, in file order; ``options`` go to ``read_cells``."""
        info = sheet if isinstance(sheet, SheetInfo) else self.sheet(sheet)
        if info.kind not in CELL_KINDS:
            raise ValueError(f"{info.name!r} is a {info.kind}, not a worksheet")
        strings = self.shared_strings
        with self.sheet_part(info) as f:
            try:
                yield from read_cells(f, strings, rich_strings, **options)
            except xml.parsers.expat.ExpatError as exc:
                raise PackageError(f"{info.part}: {exc}") from exc

    def formulas(self, info: SheetInfo, cms: int | None) -> Iterator[FormulaCell]:
        """A worksheet's or macro sheet's formula cells, in file order.

        The part is scanned; a part the scan does not take is read again with expat, from the
        item where the scan stopped.
        """
        given = 0
        try:
            with self.sheet_part(info) as f:
                try:
                    for item in scan_formulas(f, cms):
                        yield item
                        given += 1
                    return
                except NotPlainError:
                    pass
            with self.sheet_part(info) as f:
                for n, item in enumerate(read_formulas(f, cms)):
                    if n >= given:
                        yield item
        except xml.parsers.expat.ExpatError as exc:
            raise PackageError(f"{info.part}: {exc}") from exc

    def part_name(self, relative: str) -> str:
        """A part name relative to the workbook part's folder."""
        return posixpath.normpath(posixpath.join(posixpath.dirname(self.workbook_part), relative))


def _int_or(text: str, default: int) -> int:
    """An integer attribute the reader can do without: its default when it is not one."""
    try:
        return int(text)
    except ValueError:
        return default


def _integer(text: str, what: str) -> int:
    try:
        return int(text)
    except ValueError:
        raise PackageError(f"{what}: not an integer: {text[:40]!r}") from None


def _calc(element: object) -> CalcProperties:
    """The calculation settings; a number that is not one is taken as absent (none computes)."""
    get = element.get  # type: ignore[attr-defined]
    calc_id = get("calcId")
    count = get("iterateCount")
    delta = get("iterateDelta")
    try:
        iterate_delta = float(delta) if delta is not None else None
    except ValueError:
        iterate_delta = None
    return CalcProperties(
        calc_id=_int_or(calc_id, -1) if calc_id is not None else None,
        full_calc_on_load=get("fullCalcOnLoad", "0") in _TRUE,
        calc_mode=get("calcMode"),
        iterate=get("iterate", "0") in _TRUE,
        iterate_count=_int_or(count, -1) if count is not None else None,
        iterate_delta=iterate_delta,
        full_precision=get("fullPrecision", "1") in _TRUE,
    )
