"""Editing a workbook: parts, cells, formats, layout, sheets, names, pivot tables, as Excel does.

An editing layer over xlio's reading and writing; it may change in any minor release. Open a
workbook with :func:`open`, change what it holds through the :class:`Package` (its parts as stored),
its :class:`Sheet` objects (cells; columns and rows with :class:`ColumnChange` and
:class:`RowChange`; merges; the sheet's defaults with :class:`SheetFormat`; its tab color;
hyperlinks, tables and their calculated columns, conditional formats, data validation,
sparklines, notes, threaded comments, replies and pictures added; a range's hyperlinks, notes,
conditional formats and data validation cleared; tables, notes, threaded comments and drawings
copied; pivot tables refreshed and made from a :class:`PivotRefresh`, slicers and timelines;
protection, page setup, AutoFilters and sort states, frozen panes and the selection), its
:class:`Styles` (cell formats, described by :class:`Change`, and named cell styles) and its
:class:`Workbook` (sheets added, moved, hidden and selected; defined names; pivot tables changed,
refreshed together and their calculated fields and items; slicers' and timelines' choices and
connections; protection), read the edited state back with :meth:`Package.workbook`, and write it
with :meth:`Package.save`. Nothing is written until then; every part no change touches is copied as
stored, compressed bytes included.

Cells are 1-based ``(row, column)``. Text goes to the shared strings, as Excel writes it
(capture ``string_apply``); a cell format is an index into the workbook's cell formats, made or
found with :meth:`Styles.cell_format`.
"""

from __future__ import annotations

import contextlib
import dataclasses
import datetime
import functools
import inspect
import io
import os
import posixpath
import re
import shutil
import tempfile
import xml.etree.ElementTree
import xml.sax.saxutils
from collections.abc import Callable, Iterable, Iterator, Mapping, Sequence
from contextlib import ExitStack, contextmanager
from typing import Any, BinaryIO, Literal, NamedTuple, cast, get_args

import xlio
from xlio import (
    _charts,
    _fresh,
    _pivot_calc_write,
    _pivot_conditions,
    _pivot_filters,
    _pivot_join,
    _pivot_moves,
    _pivot_regroup,
    _pivot_rules,
    _pivot_select,
    _pivot_stale,
    _slicer_parts,
    _slicer_write,
    ns,
)
from xlio._book import Book
from xlio._calculated import CalculatedColumn
from xlio._calculated import apply as apply_calculated
from xlio._cf_write import FormatStep, dxf_record, numbered
from xlio._cf_write import prepare as prepare_formats
from xlio._clear import Box, ClearStep, _touched, cut, cut_validation, parse_box, ref_of
from xlio._clear import prepare as prepare_clears
from xlio._conditional import Rule
from xlio._copy_write import (
    CommentCopy,
    DrawingCopy,
    TableCopy,
    chart_parts,
    copy_chart,
    moved,
    remove_moved,
)
from xlio._copy_write import copy_comments as prepare_comment_copies
from xlio._copy_write import copy_drawings as prepare_drawing_copies
from xlio._copy_write import going as drawings_going
from xlio._copy_write import prepare_tables as prepare_table_copies
from xlio._datavalidation import DataValidation
from xlio._drawing import Anchor
from xlio._edit import PackageEdit, rels_part, unprefixed, without_empty
from xlio._errors import ErrorCode
from xlio._filter_write import autofilter_stage, sort_state_stage, table_sort_xml
from xlio._hooks import Stage, combine
from xlio._layout import (
    ColumnChange,
    MergeStep,
    ResetColumns,
    ResetRows,
    RowChange,
    SheetChange,
    SheetFormat,
    new_format,
    plan,
)
from xlio._links import LinkStep
from xlio._links import prepare as prepare_links
from xlio._markup import Respelled, as_excel_spells
from xlio._named_styles import style_format
from xlio._notes_write import NoteBox, NoteStep, ReplyStep, add_replies
from xlio._notes_write import prepare as prepare_notes
from xlio._package import ReadLimits
from xlio._page_write import PageSetupChange, outline_stage
from xlio._page_write import stage as page_stage
from xlio._panes import stage as freeze_stage
from xlio._patch import ArrayFill, CellValue, _file_value
from xlio._patch import _fill as _array_fill
from xlio._pictures_write import (
    CHART,
    DRAWING_TYPE,
    ChartStep,
    DrawingBox,
    PictureStep,
    ShapeStep,
    _remove_with_own,
    chart_sheet_drawing,
    image_size,
    image_type,
    remove_charts,
)
from xlio._pictures_write import prepare as prepare_pictures
from xlio._pivot import ALL_ITEMS, CacheValue, read_cache, read_pivot_table
from xlio._pivot_borders import bordered, draws_borders, frame_sides, table_borders
from xlio._pivot_formats import cell_formats, renumbered, restyle
from xlio._pivot_members import field_items, is_grouped
from xlio._pivot_source import rebuilt_table
from xlio._pivot_stale import StaleSource
from xlio._pivot_write import (
    CACHE_TYPE,
    FUNCTIONS,
    RECORDS_PLACEHOLDER,
    RECORDS_TYPE,
    TABLE_TYPE,
    BuildFunction,
    PivotRefresh,
    TableBuild,
    _esc,
    blank_lines,
    cache_xml,
    data_field_names,
    identity,
    layout,
    lines_without_values,
    marked_clean,
    new_cache_xml,
    new_records_xml,
    new_table_xml,
    normal_lines,
    page_places,
    pairs,
    places,
    records_xml,
    saved_form,
    table_xml,
    tabular_rows,
    with_clean_mark,
    with_values_row,
)
from xlio._protection import SheetProtection, WorkbookProtection, workbook_element
from xlio._protection import sheet_stage as protection_stage
from xlio._quote import quoted as _quoted_sheet
from xlio._restyle import (
    PIVOT_PART,
    RECORDED_FORMATS,
    Change,
    ColorSpec,
    StylesEdit,
    as_stored,
    differential,
    pivot_renumbered,
)
from xlio._richdata import SpillAt
from xlio._sheets import (
    Activate,
    AddChartSheet,
    AddSheet,
    BookEdit,
    DeleteName,
    MoveSheet,
    Platform,
    Protect,
    SelectSheets,
    SetName,
    SheetState,
    TabColor,
    _check_sheet_name,
    check_name,
)
from xlio._sheets import _Sheet as _SheetEntry
from xlio._slicers import CrossFilter, SlicerSort
from xlio._sparkline_write import prepare as prepare_sparklines
from xlio._sparklines import SparklineGroup
from xlio._structure import Hyperlink
from xlio._table_render import table_change
from xlio._table_write import TableStep, check_columns, free_name, taken_names
from xlio._table_write import prepare as prepare_tables
from xlio._tables import TableColumn, TableStyleInfo
from xlio._text import _which
from xlio._theme import read_theme
from xlio._types import cell_ref, flag, local
from xlio._validation import prepare as prepare_validations
from xlio._workbook import SheetState as SheetStateValue
from xlio._write import Blank, Cell, Edit, FileValue, Fill, Layout, Restyle, apply, refuse_unsafe

_Source = str | os.PathLike[str] | BinaryIO
ClearKind = Literal["hyperlinks", "notes", "conditional_formats", "data_validations"]
Areas = Sequence[tuple[int, int, int, int]]
"""Several rectangles of a sheet, each ``(first_row, first_column, last_row, last_column)``,
1-based, in the order they are written (a conditional format's or a validation's ranges)."""
_Names = set[str]  # inside Package, "set" is its method
_REVISION = b'xmlns:xr="http://schemas.microsoft.com/office/spreadsheetml/2014/revision"'
_REVISION2 = b'xmlns:xr2="http://schemas.microsoft.com/office/spreadsheetml/2015/revision2"'

__all__ = [
    "AddedChart",
    "Areas",
    "Change",
    "Chart",
    "ChartGradient",
    "ColumnChange",
    "DrawingBox",
    "NoteBox",
    "Package",
    "PageSetupChange",
    "PivotRefresh",
    "RowChange",
    "Sheet",
    "SheetFormat",
    "StaleSource",
    "Styles",
    "Workbook",
    "image_size",
    "image_type",
    "open",
]


@dataclasses.dataclass(frozen=True)
class ChartGradient:
    """A linear gradient fill for :meth:`Chart.set_series`, as Shape Fill > Gradient makes one.

    Attributes:
        stops: From 2 to 10 stops, each its position along the gradient, from 0 to 1, and its
            color, as :meth:`Chart.set_series` takes one; the positions do not decrease.
        angle: The gradient's direction in degrees, clockwise from left to right: 90 is down.
    """

    stops: Sequence[tuple[float, ColorSpec]]
    angle: float = 90.0

    def __post_init__(self) -> None:
        places = [p for p, _ in self.stops]
        if not 2 <= len(places) <= 10:
            raise ValueError(f"a gradient has from 2 to 10 stops, not {len(places)}")
        if not all(0 <= p <= 1 for p in places) or places != sorted(places):
            raise ValueError("a gradient's stops go from 0 to 1 in order")
        if not 0 <= self.angle < 360:
            raise ValueError(f"a gradient's angle is from 0 to less than 360: {self.angle!r}")
        for _, color in self.stops:
            _fill_color(color)


def _gradient_fill(gradient: ChartGradient) -> bytes:
    """A gradient as Excel writes one (capture ``chart_additions``, both platforms)."""
    stops = b"".join(b'<a:gs pos="%d">%s</a:gs>' % (round(p * 100_000), _fill_color(color))
                     for p, color in gradient.stops)  # fmt: skip
    return (b'<a:gradFill flip="none" rotWithShape="1"><a:gsLst>' + stops + b"</a:gsLst>"
            b'<a:lin ang="%d" scaled="1"/><a:tileRect/></a:gradFill>'
            % round(gradient.angle * 60_000))  # fmt: skip


class AddedChart(NamedTuple):
    """A chart :meth:`Sheet.add_chart` added: its parts, and its frame's id and name.

    Attributes:
        part: The chart part (``xl/charts/chart1.xml``), for :meth:`Package.chart`.
        id: The frame's id in the sheet's drawing (``cNvPr id``).
        name: The frame's name (``Chart 1``).
        style_part: The chart's style part (``xl/charts/style1.xml``), or ``None``.
        colors_part: The chart's colors part (``xl/charts/colors1.xml``), or ``None``.
    """

    part: str
    id: int
    name: str
    style_part: str | None
    colors_part: str | None


_CHART_TYPE = "application/vnd.openxmlformats-officedocument.drawingml.chart+xml"
_CHART_STYLE = "http://schemas.microsoft.com/office/2011/relationships/chartStyle"
_CHART_COLORS = "http://schemas.microsoft.com/office/2011/relationships/chartColorStyle"
_CHART_NS = "http://schemas.openxmlformats.org/drawingml/2006/chart"
_STYLE_NS = "http://schemas.microsoft.com/office/drawing/2012/chartStyle"
# a chart sheet's frame, in EMU, as each platform's Excel wrote it (capture chart_features)
_CHART_SHEET: dict[Platform, tuple[int, int]] = {
    "windows": (9299263, 6078382), "mac": (8661400, 6273800)}  # fmt: skip
# a chart's own parts: (file name, content type, relationship, root element)
_CHART_PARTS = {
    "style": ("style", "application/vnd.ms-office.chartstyle+xml", _CHART_STYLE, "chartStyle"),
    "colors": ("colors", "application/vnd.ms-office.chartcolorstyle+xml", _CHART_COLORS,
               "colorStyle"),
}  # fmt: skip


def _root_of(data: bytes, what: str) -> str:
    """The root element's ``{namespace}name`` of ``data``, an XML part given for ``what``."""
    try:
        root, _ = _charts.spans(bytes(data), what)
    except (xlio.PackageError, xml.etree.ElementTree.ParseError) as e:
        raise ValueError(f"{what}: not XML ({e})") from None
    return root.tag


class Styles:
    """The workbook's cell formats, as an edit changes them (``xl/styles.xml``).

    A record the part holds is reused, record for record, as Excel reuses it; anything new is
    appended to its list, and the counts follow. A cell format no cell uses any more is kept:
    Excel drops it, renumbering the rest, when it next saves the file.
    """

    def __init__(
        self,
        data: bytes,
        platform: Platform = "windows",
        theme_fonts: Callable[[], tuple[str, str] | None] | None = None,
        recorded: Mapping[int, str] = RECORDED_FORMATS,
        moved: Callable[[int, int], None] | None = None,
    ) -> None:
        self._edit = StylesEdit(data, recorded, moved)
        self._platform: Platform = platform
        self._theme_fonts = theme_fonts

    def cell_format(self, base: int, change: Change) -> int:
        """The index of the cell format of a cell in format ``base`` with ``change`` made.

        Args:
            base: The cell's format now (its ``s``; 0 for a cell without one).
            change: What to change; parts left ``None`` stay as in ``base``.

        Returns:
            The index to give the cell (:meth:`Sheet.set_style`).
        """
        return self._edit.cell_format(base, change)

    def number_format_id(self, code: str) -> int:
        """The id of a number format code: built-in, one the part holds, or a new one from 164."""
        return self._edit.number_format_id(code)

    def copy_format(self, index: int) -> int:
        """A new cell format identical to ``index``, appended even though the list holds it.

        Excel gives the cells of a range it merges such a copy of the top-left cell's format
        (capture ``layout_apply``, case ``merge``).
        """
        return self._edit.copy_format(index)

    def differential(self, change: Change) -> xlio.DifferentialFormat:
        """A conditional format's own format from ``change``: the parts it sets, as a ``dxf``.

        Give it to a rule (``xlio.Rule(dxf=...)``) for :meth:`Sheet.add_conditional_format`,
        which writes each rule its own ``dxf``, identical to another or not, as Excel saves them
        (capture ``add_parts``). A solid fill is written as Excel's Format Cells writes a
        rule's, no pattern named and its color the background (captures ``add_parts`` and
        ``cf_ui``). Font, fill, border and number format are taken; alignment and protection,
        which a rule's format does not take, are left out.
        """
        return differential(change)

    def add_differential(self, dxf: xlio.DifferentialFormat) -> int:
        """Add a differential format (``dxf``) to the workbook's list; returns its index.

        Appended whether or not the list holds an identical one, as Excel gives each color
        filter and each conditional format's rule its own (captures ``filter_color``, Windows,
        and ``add_parts``), and written as :meth:`differential`'s formats are. For a color
        filter's ``ColorFilter(dxf_id=...)``, from :meth:`differential` or a ``dxf`` read.
        """
        return self._edit.add_dxf(dxf_record(dxf, self._edit.dxf_number_format))

    def style_format(self, base: int, name: str) -> int:
        """The index of the cell format of a cell in format ``base`` with a named style applied.

        As Excel's Cell Styles gallery applies one (captures ``cell_styles``,
        ``cell_style_defs`` and ``cell_style_more``, both platforms; the object model applies the
        same): the cell's format takes the parts the style
        includes from the style's format and keeps its own for the rest, its apply flags set
        where its parts differ from the style's. A link gives its cell the Hyperlink style
        (``"Hyperlink"``), which includes the font alone. ``name`` is compared as Excel
        compares style names, case aside. A built-in style the workbook lacks is added as Excel
        adds it, its font in the theme's fonts at its size for the edit's platform; added
        records are appended (Excel orders them at its save, the newest style first after
        Normal), so the indexes may differ from Excel's while every cell's format is Excel's.

        Args:
            base: The cell's format now (its ``s``; 0 for a cell without one).
            name: The style's name: the workbook's own, or one of Excel's built-in ones
                (``"Good"``, ``"Heading 1"``, ``"20% - Accent1"``, ``"Currency [0]"``, ...).

        Returns:
            The index to give the cell (:meth:`Sheet.set_style`).

        Raises:
            KeyError: Neither the workbook nor Excel has a style of that name.
        """
        fonts = self._theme_fonts() if self._theme_fonts is not None else None
        if fonts is None:
            normal = re.search(r'<name val="([^"]*)"', self._edit.records["fonts"][0])
            fonts = (normal[1], normal[1]) if normal else ("Calibri", "Cambria")
        return style_format(self._edit, base, name, self._platform, fonts)

    def table_format(self, base: int, dxf: xlio.DifferentialFormat) -> int:
        """The index of the cell format of a cell in format ``base`` with a table style's format.

        ``dxf`` is the format the style gives the cell (:meth:`xlio.Table.cell_formats`), laid
        beneath the cell's own as Excel's Convert to Range writes it (capture ``table_convert``,
        both platforms): the cell's own fill, font color, bold, italic, underline,
        strikethrough, number format, alignment and border sides win; the style's fill is
        written solid, its color both pattern and background color; the font gets the style's
        parts over the cell's font, flagged applied wherever the style sets any.

        Returns:
            The index to give the cell (:meth:`Sheet.set_style`).
        """
        return self._edit.cell_format(base, table_change(self._edit, base, dxf))

    def first_identical(self, index: int) -> int:
        """The first cell format identical, record for record, to ``index``."""
        return self._edit.first_identical(index)

    def data(self) -> bytes:
        """The part as edited."""
        return self._edit.data()


class Sheet:
    """A worksheet's cells, as an edit changes them.

    Changes are kept until the package is read back or saved, then written into the sheet as
    Excel writes them: each changed cell in place, a row or cell the sheet lacks inserted in
    order, every other byte of the sheet as stored. A later change to a cell replaces an earlier
    one, except that a format set apart from the value is kept with it.

    A shared formula's cells are written as given: replacing the master of a shared-formula
    group (the cell holding its ``ref``) needs every other cell of the group written too, since
    this layer moves no formula text between cells; a group whose master is replaced while one
    of its cells keeps it is refused (:class:`xlio.PackageError`) when the package is read back
    or saved.
    """

    def __init__(self, name: str, part: str) -> None:
        self.name = name
        """The sheet's name."""
        self.part = part
        """The sheet's part (``xl/worksheets/sheet1.xml``)."""
        self._cells: dict[tuple[int, int], Cell] = {}
        self._cached: dict[tuple[int, int], FileValue | None] = {}
        self._marks: set[tuple[int, int]] = set()
        self._fills: list[Fill] = []
        self._columns: dict[tuple[int, int], ColumnChange] = {}
        self._rows: dict[int, RowChange] = {}
        self._steps: list[MergeStep] = []
        self._book: Callable[[], BookEdit] | None = None
        self._clears: list[ClearStep] = []
        self._format: SheetFormat | None = None
        self._links: list[LinkStep] = []
        self._tables: list[TableStep] = []
        self._validations: list[tuple[list[tuple[int, int, int, int]], DataValidation]] = []
        self._formats: list[FormatStep] = []
        # the rules of pivot tables changed, by the table: before it is laid out anew, and after
        self._early: dict[str, _pivot_rules.Changes] = {}
        self._late: dict[str, _pivot_rules.Changes] = {}
        self._notes: list[NoteStep] = []
        self._pictures: list[PictureStep | ShapeStep | ChartStep] = []
        self._views: list[
            _slicer_parts.AddView | _slicer_parts.SetView | _slicer_parts.RemoveView
        ] = []
        self._package: Package | None = None
        self._sparklines: list[SparklineGroup] = []
        self._calculated: dict[tuple[str, str], tuple[str, str, CalculatedColumn | None]] = {}
        self._panes: tuple[int, int] | None = None
        self._selection: Any = None
        self._replies: list[ReplyStep] = []
        self._protection: tuple[SheetProtection | None] | None = None
        self._page: PageSetupChange | None = None
        self._outline_props: dict[str, bool] | None = None
        self._autofilter: tuple[xlio.AutoFilter | None] | None = None
        self._sort_state: tuple[xlio.SortState | None] | None = None
        self._table_sorts: dict[str, xlio.SortState | None] = {}
        self._stored_tables: Callable[[], dict[str, tuple[str, list[str]]]] | None = None
        self._drawing_ids: Callable[[], int] | None = None
        self._table_name: Callable[[str | None], str] | None = None
        self._default_style: Callable[[], str | None] | None = None
        self._table_copies: list[TableCopy] = []
        self._comment_copies: list[CommentCopy] = []
        self._drawing_copies: list[DrawingCopy] = []
        self._drawing_cuts: list[DrawingCopy] = []  # blocks cut from it to another sheet
        self._chart_removes: list[list[str]] = []  # each chart removed, by its parts
        self._find_table: Callable[[str, str], tuple[str, str, Box]] | None = None
        self._sheet_part: Callable[[str], str] | None = None
        self._pivot_steps: list[_PivotStep] = []
        self._find_pivot: Callable[[str, str, bool], _PivotStep] | None = None
        self._edit_platform: Platform = "windows"
        self._pivot_adds: list[_PivotAdd] = []
        self._pivot_removes: list[_PivotStep] = []
        self._pivot_room: Callable[[str], _PivotRoom] | None = None
        self._styles: Callable[[], Styles] | None = None
        self._stored_cells: Callable[[str, str], list[tuple[int, int]]] | None = None

    def _style_of(self, at: tuple[int, int]) -> int | None:
        old = self._cells.get(at)
        if isinstance(old, Restyle):
            return old.style
        if isinstance(old, Edit):
            return old.style
        return None

    def set(
        self, row: int, column: int, value: CellValue | None, *, style: int | None = None
    ) -> None:
        """Give a cell a constant (``None``: no value), dropping any formula it has.

        Args:
            row: The row, 1-based.
            column: The column, 1-based.
            value: A number (``int`` is taken as a number), text, a boolean or an
                :class:`xlio.ErrorCode`. Text goes to the shared strings; an error is written
                as Excel writes it (a newer error as ``#VALUE!`` with a rich value).
            style: The cell format to give the cell; ``None`` keeps the one it has.
        """
        at = (row, column)
        if style is None:
            style = self._style_of(at)
        self._cells[at] = Edit(None, _file_value(value), style=style)

    def set_formula(
        self,
        row: int,
        column: int,
        formula: str,
        *,
        value: CellValue | None = None,
        array_ref: str | None = None,
        dynamic: bool = False,
        style: int | None = None,
        recalculate: bool = False,
    ) -> None:
        """Give a cell a formula, in file form (no leading ``=``), and its cached result.

        Args:
            row: The row, 1-based.
            column: The column, 1-based.
            formula: The formula as the file stores it.
            value: Its cached result; ``None`` writes none.
            array_ref: The range of an array formula whose master this cell is (``"B1:B5"``).
            dynamic: With ``array_ref``, a dynamic array (marked with the dynamic-array cell
                metadata, which the workbook gains if it has none).
            style: The cell format to give the cell; ``None`` keeps the one it has.
            recalculate: Mark the formula for Excel to recalculate (``ca="1"``, and ``aca="1"``
                on an array's master).
        """
        at = (row, column)
        if style is None:
            style = self._style_of(at)
        self._cells[at] = Edit(formula, _file_value(value), array_ref, dynamic, style=style)
        if recalculate:
            self._marks.add(at)

    def set_fill(self, fill: ArrayFill) -> None:
        """Write the values an array formula fills: a dynamic array's spilled cells, say.

        Each cell of the range takes ``fill.value_at(row, column)`` when it is written, so the range
        is never held at once: a number, a boolean or an error as a value, text as a formula's
        cached string (``t="str"``, the text in ``<v>``, the shared strings untouched), as Excel
        writes the text an array formula fills (capture ``spill_text``, both platforms), ``None`` an
        empty cell that keeps its format. A cell this sheet also gets through :meth:`set`,
        :meth:`set_formula` or :meth:`clear` takes that instead (the array's master cell, for one).
        """
        self._fills.append(_array_fill(fill))

    def set_style(self, row: int, column: int, style: int) -> None:
        """Give a cell a cell format (its ``s``; 0 for none), keeping its content.

        A cell the sheet lacks is added, empty, with the format.
        """
        at = (row, column)
        old = self._cells.get(at)
        self._cells[at] = old._replace(style=style) if isinstance(old, Edit) else Restyle(style)

    def clear(self, row: int, column: int) -> None:
        """Empty a cell, keeping its format (a cell with none is removed)."""
        self.set(row, column, None)

    def set_cached(self, row: int, column: int, value: CellValue | None) -> None:
        """Replace the cached result of a formula cell the sheet holds; ``None`` keeps it.

        Excel's own record of an error held in a rich value is kept while the error is the
        same.
        """
        self._cached[row, column] = _file_value(value)

    def mark_recalculate(self, row: int, column: int) -> None:
        """Mark a formula cell the sheet holds for Excel to recalculate (``ca="1"``)."""
        self._marks.add((row, column))

    def set_columns(self, first: int, last: int, change: ColumnChange) -> None:
        """Change columns ``first`` to ``last`` (1-based, inclusive): width, hiding, format.

        Written as Excel writes them (captures ``layout_apply`` and ``col_spans``): a ``<col>``
        covering more is split, and columns left alike share one again. A column the sheet has
        no ``<col>`` for, given a format or shown, takes the sheet's default width; a sheet that
        states none needs ``width`` given.
        """
        if not 1 <= first <= last <= 16_384:
            raise ValueError(f"not a range of columns: {first} to {last}")
        earlier = self._columns.get((first, last))
        if isinstance(earlier, ResetColumns) and not isinstance(change, ResetColumns):
            change = ResetColumns(**_given(change))  # type: ignore[arg-type]  # joins it
        self._columns[first, last] = change

    def reset_columns(self, first: int, last: int) -> None:
        """Return columns ``first`` to ``last`` to the sheet's defaults.

        Their width, hiding and format go (``width``, ``customWidth``, ``bestFit``, ``hidden``,
        ``style``), and a column left with nothing of its own loses its ``<col>``, as Excel
        leaves columns cut away (capture ``line_reset``, alike on both platforms). Their outline
        level and ``collapsed`` stay: give ``ColumnChange(outline_level=0)`` too where they go
        (Excel's cut moves them with the columns). The cells keep their own formats.
        """
        self.set_columns(first, last, ResetColumns())

    def reset_rows(self, first: int, last: int) -> None:
        """Return rows ``first`` to ``last`` to the sheet's defaults.

        Their height, hiding and format go (``ht``, ``customHeight``, ``hidden``, ``s``,
        ``customFormat``), as Excel leaves rows cut away (capture ``line_reset``, both
        platforms). Their outline level and ``collapsed`` stay, as for :meth:`reset_columns`.
        """
        self.set_rows(first, last, ResetRows())

    def set_outline_properties(
        self, *, summary_below: bool | None = None, summary_right: bool | None = None
    ) -> None:
        """Set where the sheet's outline puts summary rows and columns (``sheetPr/outlinePr``).

        Written as Excel writes Data > Outline Settings (capture ``outline_group``, case
        ``above``): ``summaryBelow="0"`` or ``summaryRight="0"`` where not the default, which
        removes the attribute. ``None`` leaves each as it is.
        """
        self._outline_props = {
            **(self._outline_props or {}),
            **{k: v for k, v in (("summary_below", summary_below),
                                 ("summary_right", summary_right)) if v is not None},
        }  # fmt: skip

    def set_rows(self, first: int, last: int, change: RowChange) -> None:
        """Change rows ``first`` to ``last`` (1-based, inclusive): height, hiding, format.

        A row the sheet lacks is added. A height Excel would fit, and the font descent a row of
        larger text takes, are the caller's to compute.
        """
        if not 1 <= first <= last <= 1_048_576:
            raise ValueError(f"not a range of rows: {first} to {last}")
        for row in range(first, last + 1):
            earlier = self._rows.get(row)
            if isinstance(earlier, ResetRows) and not isinstance(change, ResetRows):
                self._rows[row] = ResetRows(**_given(change))  # type: ignore[arg-type]  # joins the reset
            else:
                self._rows[row] = change

    def merge(self, first_row: int, first_column: int, last_row: int, last_column: int) -> None:
        """Merge a range of cells, as Excel's Merge Cells does.

        The top-left cell keeps its content; the others are emptied, and every cell of the
        range takes a copy of the top-left cell's format (capture ``layout_apply``, case
        ``merge``). Merges, unmerges and cell changes apply in the order they are asked for,
        as one Excel edit after another: the copy is of the format the top-left cell has at
        this call (a format given it earlier in the same edit included), a change made earlier
        to another cell of the range is emptied with it, and a change made later is kept.

        A merge that meets a dynamic array's spill leaves it as Excel does (capture
        ``spill_merge``, both platforms): its formula stays at its anchor, or moves to the
        merge's top-left cell where the merge covers the anchor elsewhere and that cell is empty,
        as an array of that one cell caching ``#SPILL!`` (a rich value with the extent it
        spilled over), marked for Excel to recalculate; the cells it spilled over are emptied.
        Formulas that read them keep their cached results (xlio computes nothing).

        Refused (``ValueError``) when the package is read back or saved: a range of one cell; one
        that overlaps another merge; one over an array formula entered as such (Excel's "You
        can't change part of an array"), but for an array of one cell at the merge's top left;
        one over a dynamic array's anchor whose top-left cell holds content, or whose cells this
        edit also sets; and one that empties the first cell of a shared formula another cell
        keeps.
        """
        ref = _range_ref(first_row, first_column, last_row, last_column)
        top = (first_row, first_column)
        self._steps.append(MergeStep("merge", ref, self._style_of(top)))
        for at in [*self._cells, *self._cached, *self._marks]:
            if first_row <= at[0] <= last_row and first_column <= at[1] <= last_column:
                old = self._cells.get(at)
                if at == top:  # keeps its content, takes the merge's copy
                    if isinstance(old, Edit):
                        self._cells[at] = old._replace(style=None)
                    else:
                        self._cells.pop(at, None)
                else:
                    self._cells.pop(at, None)
                    self._cached.pop(at, None)
                    self._marks.discard(at)

    def unmerge(self, first_row: int, first_column: int, last_row: int, last_column: int) -> None:
        """Undo the merge of exactly this range (``ValueError`` at the save if there is none).

        The merge may be one stored or one made earlier in this edit.
        """
        self._steps.append(
            MergeStep("unmerge", _range_ref(first_row, first_column, last_row, last_column))
        )

    def _clear(self, kind: ClearKind, r1: int, c1: int, r2: int, c2: int) -> None:
        _range_ref(r1, c1, r2, c2)  # refuses a range off the grid
        box = (r1, c1, r2, c2)
        if kind == "hyperlinks":  # a link set earlier in this edit goes too
            self._links = [k for k in self._links if not _touched(ref_of(k.box), [box])]
        if kind == "notes":  # a note added earlier in this edit goes too
            self._notes = [n for n in self._notes
                           if not _touched(ref_of((n.row, n.column) * 2), [box])]  # fmt: skip
        if kind == "conditional_formats":  # so are the ranges of a format added earlier
            self._clear_formats(box)
            return
        if kind == "data_validations":  # so are the ranges of a rule added earlier
            self._validations = [(cut_validation(a, box), v) for a, v in self._validations]
            self._validations = [(a, v) for a, v in self._validations if a]
        self._clears.append(ClearStep(kind, box))

    def _clear_formats(self, box: Box) -> None:
        tables = self._package._rule_tables(self) if self._package is not None else None
        changes = [(t, t.cleared(box)) for t in tables or ()]  # refused before anything changes
        gone = set()
        for table, change in changes:
            table.changes.update(change)
            gone |= {(table.key, k) for k, c in change.items() if c.boxes is None}
        for step in self._formats:
            if step.table is None:
                visual = step.rule.type in ("dataBar", "colorScale", "iconSet")
                step.areas = cut(step.areas, box, visual=visual)
        self._formats = [f for f in self._formats if f.areas and (f.table, f.token) not in gone]
        after = self._package is not None and self._package._laid_out(self)
        self._clears.append(ClearStep("conditional_formats", box, tables is None, after))

    def clear_hyperlinks(
        self, first_row: int, first_column: int, last_row: int, last_column: int
    ) -> None:
        """Remove the hyperlinks of a range, as Excel's Clear Hyperlinks does.

        A link any cell of the range touches goes whole, one over several cells included; its
        external relationship goes when no other link uses it, and ``<hyperlinks>`` when it
        empties (``tests/captures/windows/clear_ops.tsv``). The cells keep their values and
        formats (the Hyperlink style included).

        Raises:
            ValueError: A range off the grid.
        """
        self._clear("hyperlinks", first_row, first_column, last_row, last_column)

    def clear_notes(
        self, first_row: int, first_column: int, last_row: int, last_column: int
    ) -> None:
        """Remove the notes and threaded comments of a range, as Excel's Clear Comments does.

        A note goes with its box (its VML shape), a threaded comment with its replies. An
        author no note names any more goes. With no note left, the comments part goes, and the
        VML part with ``<legacyDrawing>`` when it holds no other shape; with no threaded comment
        left, its part goes; the workbook's persons stay
        (``tests/captures/windows/clear_ops.tsv``).

        Raises:
            ValueError: A range off the grid.
        """
        self._clear("notes", first_row, first_column, last_row, last_column)

    def clear_conditional_formats(
        self, first_row: int, first_column: int, last_row: int, last_column: int
    ) -> None:
        """Take a range out of every conditional format, as Excel's Clear Formats does.

        Each format's ranges lose the range's cells, cut and ordered as Excel cuts them; one
        whose ranges empty goes with its rules, and an Excel 2010 format in the extension list
        likewise (``tests/captures/windows/clear_ops.tsv`` and ``clear_cuts.tsv``). The cells'
        own formats stay: Clear Formats also removes those, which is :meth:`set_style`'s.

        A pivot table's rule (one made over its values, or one of its fields') loses the cells as
        the others do, as Excel's Clear Rules > Clear Rules from Selected Cells does
        (``tests/captures/windows/pivot_conditions_selected_4.tsv``): the table's part names the
        cells left by their items anew, and no more the field or the values it was for, so that a
        refresh keeps those cells; the record goes with the rule. One no cell of the range touches
        stays as it is.

        Raises:
            ValueError: A range off the grid, or one that cuts a rule of a pivot table that does not
                lie on the table's values as it is laid out (a file another program wrote).
        """
        self._clear("conditional_formats", first_row, first_column, last_row, last_column)

    def clear_data_validations(
        self, first_row: int, first_column: int, last_row: int, last_column: int
    ) -> None:
        """Take a range out of every data validation rule, as Data Validation's Clear All does.

        Each rule's ranges lose the range's cells, the areas it does not touch kept first, then
        the pieces of those it cuts; a rule whose ranges empty goes, and a rule in the Excel 2010
        extension likewise (captures ``dv_clear``, both platforms). Rules added earlier in the
        same edit are cut too; a rule added after the clear is written after the sheet's.

        Raises:
            ValueError: A range off the grid.
        """
        self._clear("data_validations", first_row, first_column, last_row, last_column)

    def set_hyperlink(
        self, first_row: int, first_column: int, last_row: int, last_column: int, link: Hyperlink
    ) -> None:
        """Put a hyperlink on a range (one cell: the same row and column twice).

        The link's ``target`` (a URL or path, related to the sheet as an external target) or
        ``location`` (a place in the workbook, ``Sheet2!A1`` or a name), its ``tooltip`` and its
        ``display`` are written; its ``ref`` and ``relationship_id`` are not (the range is the
        place, the relationship is made). Written as Excel saves a link (captures ``add_parts``
        and ``note_anchor``, both platforms): a ``<hyperlink>`` in ``<hyperlinks>``, made in its
        place where the sheet has none, with a random revision id where the sheet declares the
        revision namespace. Every link the range touches goes first, as
        :meth:`clear_hyperlinks` takes it, and a later link on the same cells replaces an
        earlier one. The cells keep their formats: Excel also gives them the Hyperlink cell style
        (capture ``note_anchor`` and ``tests/captures/windows/add_ops.tsv``), which is the caller's
        (:class:`Styles`).

        Raises:
            ValueError: A range off the grid, or a link with both a target and a location, or
                neither, or a target holding a control character other than a tab or a line
                break, which a relationship cannot hold.
        """
        _range_ref(first_row, first_column, last_row, last_column)
        if (link.target is None) == (link.location is None):
            raise ValueError("a link needs a target or a location, not both")
        if link.target is not None:
            refuse_unsafe(link.target, "a link's target")
        self._links.append(LinkStep((first_row, first_column, last_row, last_column),
                                    link.target, link.location, link.tooltip,
                                    link.display))  # fmt: skip

    def add_table(
        self,
        first_row: int,
        first_column: int,
        last_row: int,
        last_column: int,
        *,
        columns: Sequence[TableColumn],
        name: str | None = None,
        style: TableStyleInfo | None = None,
        header: bool = True,
        totals: bool = False,
        insert_row: bool = False,
    ) -> str:
        """Make a table of a range, as Excel saves one it adds; returns the table's name.

        ``columns`` name the table's columns, one per column of the range, in order: their
        ``name`` (which the header cells must hold: their values are the caller's to set),
        ``calculated_formula``, ``header_row_dxf_id`` and ``data_dxf_id`` (differential formats
        of the workbook, by index), and with ``totals`` their ``totals_row_label``,
        ``totals_row_function``, ``totals_row_formula`` and ``totals_row_dxf_id`` are written;
        ids are made. Formulas
        are in file form, without ``=``, never parsed. ``style`` is the table style; ``None``
        gives the workbook's default table style (``tableStyles defaultTableStyle``) with row
        stripes, as Excel's Create Table dialog and its object model both do (capture
        ``table_ui``, the dialog on the Mac, and ``tests/captures/windows/add_ops.tsv``):
        ``TableStyleMedium2`` in a workbook Excel made, ``TableStyleMedium9`` in one XlsxWriter
        made; a workbook naming none gets ``TableStyleMedium2`` (not captured). A style without a
        name writes its flags only, as Excel does for a table without a style.
        The range's first row is the header row, which ``header`` must say (``True``): Excel
        makes no table without one. Asked for a table without headers, it inserts a header row
        above the range, shifting the cells below down, and writes ``Column1``, ``Column2``, ...
        in it (capture ``table_ui``, Excel for Mac's Create Table dialog): cell edits that are the
        caller's, before a table with a header. ``totals`` says whether the range's last row is
        the totals row. ``insert_row`` marks the only data row as the row for new data
        (``insertRow="1"``), as Excel writes a table whose data rows are all removed; the
        caller says when.

        Written as Excel saves a table (capture ``add_parts``, both platforms): a part
        ``xl/tables/tableN.xml`` (its id one past the workbook's highest, random revision ids,
        an autofilter over the header and data rows with the table's revision id), its
        relationship and content type, and the sheet's ``<tableParts>``. Without ``name``, the
        first ``TableN`` the workbook does not hold.

        Raises:
            ValueError: ``header=False``; a range off the grid; columns that do not fit the
                range's width or repeat a name (in any case); no data row; a name Excel
                refuses, or one the workbook holds as a table or a defined name. At the save:
                a range that overlaps a table or a merge.
        """
        _range_ref(first_row, first_column, last_row, last_column)
        if not header:
            raise ValueError("a table has a header row: insert one above the range first")
        step = TableStep((first_row, first_column, last_row, last_column), tuple(columns),
                         name, style, header, totals, insert_row)  # fmt: skip
        check_columns(step)
        if self._table_name is None:
            raise ValueError("a sheet not from a package")
        chosen = self._table_name(name)
        if style is None:
            found = self._default_style() if self._default_style is not None else None
            style = TableStyleInfo(found or "TableStyleMedium2", False, False, True, False)
        self._tables.append(dataclasses.replace(step, name=chosen, style=style))
        return chosen

    def set_calculated_column(
        self, table: str, column: str, calculated: CalculatedColumn | None
    ) -> None:
        """Make a column of a table on this sheet a calculated column, as Excel records one.

        Written at the save as :func:`xlio.patch` writes ``calculated_formulas``, as Excel records
        a formula typed into the column that fills it (captures ``table_calc``, ``table_dxf`` and
        ``table_grow``, alike on both platforms): the column's ``<tableColumn>`` gains
        ``<calculatedColumnFormula>`` as its first child, replacing one it holds, and its
        ``dataDxfId`` names a differential format added through :attr:`Package.styles`, with
        ``calculated.number_format`` (the typed cell's) in the id and code Excel gives it.
        ``None`` removes the column's calculated formula and keeps its ``dataDxfId``, as clearing
        every data cell of the column does in Excel. Nothing else in the table part changes. The
        cells are the caller's: Excel fills the column's data rows with the formula
        (:meth:`set_formula`) and gives those without a number format of their own the typed
        cell's (:meth:`Styles.cell_format`, :meth:`set_style`). A later call for the same column
        replaces an earlier one.

        Args:
            table: A table on this sheet, stored or added in this edit (:meth:`add_table`), by
                the name formulas use (``displayName``), case aside.
            column: The column's name, case aside.
            calculated: The column's calculated formula and the typed cell's number format, or
                ``None`` to remove the formula.

        Raises:
            KeyError: This sheet has no such table, or the table no such column.
            ValueError: The formula starts with ``=``.
        """
        if calculated is not None and calculated.formula.startswith("="):
            raise ValueError("a formula as the file stores it, without '='")
        tables = dict(self._stored_tables()) if self._stored_tables is not None else {}
        for step in self._tables:
            if step.name is not None:
                tables[step.name.casefold()] = (step.name, [c.name for c in step.columns])
        found = tables.get(table.casefold())
        if found is None:
            raise KeyError(f"no table named {table!r} on sheet {self.name!r}")
        if column.casefold() not in {c.casefold() for c in found[1]}:
            raise KeyError(f"table {found[0]!r} has no column {column!r}")
        self._calculated[table.casefold(), column.casefold()] = (found[0], column, calculated)

    def add_conditional_format(
        self, areas: Areas, rule: Rule, *, position: Literal["first", "last"] = "first"
    ) -> list[tuple[int, int, int, int]]:
        """Format the cells of ``areas`` by a rule, as Excel saves a conditional format.

        ``rule`` is the reader's type: one read from a sheet writes into another. Its type,
        formulas (file form, without ``=``, never parsed), format (``dxf``), ``stop_if_true``,
        operator, text, time period, rank, percent, bottom, averages and its color scale, data
        bar or icon set are written; its ``priority``, ``dxf_id`` and ``id`` are made. Written
        as Excel saves the eight kinds of rule of capture ``add_parts`` (both platforms): a
        ``<conditionalFormatting>`` of ``areas`` in its schema place, the format as a new
        differential format of the workbook (each rule its own), and for a rule with an Excel
        2010 twin (``x14``, as a data bar has) the twin in the sheet's extension, joined by a
        random id. A rule of the extension alone (``extension``) is written there only, its
        format inline. A format's number format given by its code (no id) takes the id and code
        Excel gives it in a differential format, on both platforms (captures ``dxf_ids`` and
        ``dxf_ids_rest``): a built-in format Excel's own (``0%`` is 13, not 9; ``# ?/?`` is 17,
        its space escaped), a custom code the workbook's ``numFmts`` hold its id there, another
        custom code a new id from 164, not added to ``numFmts``.

        ``position`` is where the rule comes among the sheet's rules. ``"first"``, as Excel's New
        Rule dialog adds one, on both platforms (capture ``cf_ui``): priority 1, the sheet's rules
        (and those added before it) moving down one. ``"last"``, as Excel's object model adds one
        (``tests/captures/windows/add_ops.tsv``): the next priority after the sheet's. Either way
        the rule goes after the sheet's formats in the file, or at the end of the one whose ranges
        are the same; its format is appended to the workbook's, the formats of rules added in one
        edit last rule first. Rules added in one edit take one position.

        Over the values of a pivot table, every cell of ``areas`` one of its values (its totals
        included), the rule is the table's, as Excel's New Formatting Rule dialog makes one for
        selected cells (``tests/captures/windows/pivot_conditions_selected_1.tsv`` to ``_4.tsv``,
        any kind of rule): ``pivot="1"`` on the sheet's format, and in the table's part a record
        naming those values by its fields' items, which a refresh or a change of the table, in
        this edit or later in Excel, keeps the rule on. Excel puts the rule of a group's every line
        and its subtotal on the subtotal alone, and with the values on the rows the rule of a
        subtotal on the group's lines of its data field too: the cells written, and returned, are
        those the rule applies to. The table may be stored, refreshed or changed earlier in this
        edit, or added in it. A rule with a cell off the values (a label, a cell beside, two
        tables) is the sheet's own; so is one over a table on an OLAP cube, or from an item's own
        line of no values with the values on the rows, whose rules are not captured.

        Returns:
            The cells the rule applies to, ``(first_row, first_column, last_row, last_column)``
            each: ``areas`` as given, but for a pivot table's rule.

        Raises:
            ValueError: No areas, an area off the grid, or a position not ``"first"`` or
                ``"last"``, or not the one of rules added earlier in the edit. At the save: a
                rule without a type,
                a color scale, data bar or icon set rule without its own or with a format, a
                twin of another type, or an extension the sheet writes otherwise than Excel.
        """
        boxes = self._areas(areas, "conditional format")
        if position not in ("first", "last"):
            raise ValueError(f"not a position: {position!r}")
        first = position == "first"
        if any(f.first != first for f in self._formats):
            raise ValueError("rules added in one edit take one position")
        package = self._package
        for table in (package._rule_tables(self) if package is not None else None) or ():
            made = table.made(boxes) if table.key else None
            if package is None or made is None or made.boxes is None:
                continue
            package._rules_made += 1
            token = _pivot_rules.FIRST_TOKEN + package._rules_made
            table.changes[token] = made
            self._formats.append(FormatStep(boxes, rule, None, first, table.key, token))
            return list(made.boxes)
        self._formats.append(FormatStep(boxes, rule, first=first))
        return boxes

    def add_chart(
        self,
        chart: bytes,
        *,
        box: DrawingBox,
        style: bytes | None = None,
        colors: bytes | None = None,
        name: str | None = None,
        description: str | None = None,
    ) -> AddedChart:
        """Put a chart over the sheet's cells, from its part's bytes; returns its parts and frame.

        The chart part (``xl/charts/chartN.xml``, the first number no part has) is written as
        given, and so are its style and colors parts where given (``styleN.xml`` and
        ``colorsN.xml``, numbered as the chart where those names are free), related from it in
        that order (``rId1``, ``rId2``), each with its content type, as Excel saves a chart it
        inserts. The sheet's drawing part (made, with ``<drawing>``, where it has none) gains the
        anchor ``box`` gives, around a frame (``graphicFrame``) related to the chart: its id one
        past the drawing's highest and its name ``Chart N``, N one less than the id, as Excel
        numbers a drawing's objects (``tests/files/excel/drawings.xlsx``); Excel opens such a
        workbook without a repair and keeps the frame, and the style and colors parts Excel
        saved with each of :func:`xlio.chart_template`'s column, bar, line, pie and scatter charts
        (capture ``chart_add``, both platforms; the area, doughnut, radar and stock charts are not
        recorded so).
        The chart's caches are those its bytes hold; :meth:`Package.chart` with the returned
        ``part`` changes them, and the rest of the chart, in the same edit.

        Args:
            chart: The chart part's XML (``c:chartSpace``), written as given.
            box: Where the chart is: its anchor, measured by the caller.
            style: The chart's style part's XML (``cs:chartStyle``), or ``None`` for none.
            colors: The chart's colors part's XML (``cs:colorStyle``), or ``None`` for none.
            name: The frame's name; ``None``: Excel's, ``Chart N``.
            description: Its alternative text (``descr``); ``None`` writes none.

        Raises:
            ValueError: A part that is not XML or not of its kind (``chart``, ``style`` and
                ``colors`` by their root elements). At the save: a drawing part not as Excel
                writes it.
        """
        package = self._package
        if package is None or self._drawing_ids is None:
            raise ValueError("a sheet not from a package")
        part, made = package._add_chart_parts(chart, style, colors)
        frame = max([self._drawing_ids(), *(p.id for p in self._pictures), 1]) + 1
        chosen = name if name is not None else f"Chart {frame - 1}"
        self._pictures.append(ChartStep(box, frame, chosen, description, part))
        return AddedChart(part, frame, chosen, made["style"], made["colors"])

    def remove_chart(self, name: str | None = None, *, part: str | None = None) -> None:
        """Remove a chart of this sheet: its frame, its parts and their relationships.

        As Delete does on the chart selected (capture ``chart_change``, case ``deleted``): the
        chart's style and colors parts go with it. A chart this edit added goes too.

        Args:
            name: The chart's name (its frame's, ``Chart 1``), case aside.
            part: The chart's part (``Chart.part``, ``AddedChart.part``), instead of its name: two
                charts of a sheet can have one name. Either part of a chart the file holds in two
                forms (``Chart.branch``) removes both.

        Raises:
            TypeError: Both a name and a part, or neither.
            KeyError: The sheet has no chart of that name or part.
            ValueError: Two charts of that name on the sheet. At the save: a chart in a group of
                shapes.
        """
        if (name is None) == (part is None):
            raise TypeError("remove_chart takes a chart's name or its part, one of them")
        package = self._package
        if package is None:
            raise ValueError("a sheet not from a package")
        package._driver_names()
        reading = package._reading
        assert reading is not None
        frames: dict[int, list[str]] = {}
        shown: set[int] = set()  # the frames asked for
        if self.name in [s.name for s in reading.sheets]:
            for chart in reading[self.name].charts:
                frame = chart.frame
                if frame is None:
                    continue
                frames.setdefault(frame.id or 0, []).append(chart.part)
                if _is_chart(name, part, frame.name, chart.part):
                    shown.add(frame.id or 0)
        stored = [parts for i, parts in frames.items()
                  if i in shown and parts not in self._chart_removes]  # fmt: skip
        added = [p for p in self._pictures
                 if isinstance(p, ChartStep) and _is_chart(name, part, p.name, p.part)]  # fmt: skip
        what = f"named {name!r}" if part is None else f"of part {part!r}"
        if not stored and not added:
            raise KeyError(f"no chart {what} on sheet {self.name!r}")
        if len(stored) + len(added) > 1:
            raise ValueError(f"two charts {what} on sheet {self.name!r}")
        if stored:
            self._chart_removes.append(stored[0])
            gone = stored[0]
        else:
            self._pictures.remove(added[0])
            _remove_with_own(package._edit, added[0].part)
            gone = [added[0].part]
        for part in gone:
            package._chart_changes.pop(part, None)

    def add_picture(
        self,
        image: bytes,
        *,
        box: DrawingBox,
        name: str | None = None,
        description: str | None = None,
        lock_aspect: bool = True,
        cstate: Literal["print"] | None = None,
    ) -> int:
        """Put a picture over the sheet's cells; returns its id (``cNvPr id``).

        Written as Excel writes a picture it inserts, by its Insert > Picture dialog and its object
        model, alike on both platforms (captures ``picture_add`` and ``picture_types``, Excel for
        Mac, and ``tests/captures/windows/picture_add.tsv``, Excel for Windows): the sheet's drawing
        part (made, with ``<drawing>``, where it has none) gains the anchor ``box`` gives, the
        picture (``Picture N``, its id two past the drawing's highest, a random ``a16:creationId``)
        and its position and size; the image is stored once, as given, a picture of the same
        bytes, on this sheet or another, sharing it. Excel stores most images as they are, but not
        always one it marks for print (``cstate``; captures ``picture_dpi``, ``picture_routes``,
        ``picture_marks``, ``picture_bands`` and ``picture_edges``). By its Insert Picture dialog,
        Excel marks a picture shown at 220.5 ppi or more (its pixels over the size it is shown
        at, across or down): Excel for Windows shows a picture at its file's resolution, Excel
        for Mac at a size in whole points, rounded down, so that on the Mac a picture's pixel
        size counts as well (a 40 x 20 px PNG of 206 dpi is marked, a 600 x 300 px one of 219.99
        dpi is not). Excel stores a marked picture resampled to about 220 ppi, as a JPEG or a
        smaller PNG, where that is smaller than the file given, and as given otherwise: whether
        it is re-encoded depends on the image's content, not on a resolution alone.
        Excel for Mac's scripting marks every raster picture and re-encodes it in its own type.
        xlio stores the image as given in every case, its mark only as ``cstate`` asks, where
        Excel would re-encode it (``QUIRKS.md``, "A picture's bytes are stored as given").

        ``lock_aspect`` locks the aspect ratio (``noChangeAspect``), as the dialog and Windows'
        ``Shapes.AddPicture2`` do; ``False`` writes the lock bare, as Excel for Mac's scripting
        does.

        Args:
            image: The image's bytes: PNG, GIF, JPEG, TIFF, EMF or WMF (:func:`image_type`),
                stored as given.
            box: Where the picture is and its size, measured by the caller.
            name: The picture's name; ``None``: Excel's, ``Picture N``.
            description: Its alternative text (``descr``); ``None`` writes none, as Excel does.
            lock_aspect: Lock the aspect ratio, as Excel's dialog does.
            cstate: ``"print"`` marks the picture for print-quality compression
                (``a:blip cstate``), as Excel's dialog marks one shown at 220.5 ppi
                or more (Excel for Windows at its file's resolution, Excel for Mac at
                whole points). The caller decides; the bytes are kept as given either
                way.

        Raises:
            ValueError: An image of another type: BMP and WebP (Excel stores them as PNG, which
                xlio cannot make), SVG (not built). At the save: a drawing part
                not as Excel writes it.
        """
        kind = image_type(image)
        if self._drawing_ids is None:
            raise ValueError("a sheet not from a package")
        highest = max([self._drawing_ids(), *(p.id for p in self._pictures)])
        picture_id = max(highest, 1) + 2
        chosen = name if name is not None else f"Picture {picture_id - 1}"
        self._pictures.append(PictureStep(bytes(image), kind, box, picture_id, chosen,
                                          description, lock_aspect, cstate))  # fmt: skip
        return picture_id

    def set_note(self, row: int, column: int, text: str, *, author: str = "", box: NoteBox) -> None:
        """Put a note on a cell, replacing any note the cell has, as Excel's ``AddComment`` does.

        Written as Excel writes a note it adds on the edit's platform (:func:`open`'s
        ``platform``; capture ``add_parts``, both platforms): in the sheet's comments part (made
        where it has none), ``author`` listed once, the authors in the order of their first note,
        the note in cell order, its text one bold run in the platform's note font (Windows Tahoma
        9, Mac Tahoma 10); a hidden box in the sheet's VML part (made where it has none), after
        the others, at ``box``; the sheet's ``<legacyDrawing>``, relationships and content types
        where it has none. Only ``text`` is written: the bold "Author:" line Excel's own command
        starts a note with is text a person may keep or delete.

        Args:
            row: The cell's row, 1-based.
            column: The cell's column, 1-based.
            text: The note's text.
            author: The note's author, as listed in the comments part.
            box: Where the note's box is drawn, measured by the caller.

        Raises:
            ValueError: A cell off the grid, or one that has a threaded comment set in this edit.
                At the save: a part not as Excel writes it.
        """
        self._note(NoteStep(row, column, text, author, box))

    def add_comment(
        self,
        row: int,
        column: int,
        text: str,
        *,
        author: str,
        replies: Sequence[tuple[str, str]] = (),
        when: datetime.datetime | None = None,
        box: NoteBox,
    ) -> None:
        """Start a threaded comment on a cell, with its replies, as Excel writes one.

        Written as Excel writes a threaded comment (capture ``add_parts``, Windows): the sheet's
        threaded comments part (made where it has none) in cell order, the comment and each
        reply with ``dT``, the author's person and an id; the workbook's persons part lists each
        author once by name (``displayName`` and ``userId`` the name, ``providerId="None"``, a
        random id), a person of that name already listed reused; and the placeholder note Excel
        writes beside it, author ``tc={id}``, with Excel's notice and the texts, its box at
        ``box`` (a note's, as :meth:`set_note` draws it). Each reply is a threaded comment with
        the first's ``parentId``, and a ``Reply:`` line in the notice, as Excel writes one
        (capture ``reply_add``, Windows; :meth:`add_reply`).

        Args:
            row: The cell's row, 1-based.
            column: The cell's column, 1-based.
            text: The comment's text.
            author: Its author's name.
            replies: The replies, each ``(author, text)``, in order.
            when: When it was written (``dT``, in UTC to hundredths of a second; a naive time
                is taken as UTC); ``None``: the clock at the save.
            box: Where the placeholder note's box is drawn, measured by the caller.

        Raises:
            ValueError: A cell off the grid, or one given a note or a threaded comment in this
                edit; a text or an author holding a control character other than a tab or a line
                break, which a threaded comment's part cannot hold. At the save: a cell that has a
                note or a threaded comment.
        """
        for given in (text, author, *(x for reply in replies for x in reply)):
            refuse_unsafe(given, "a threaded comment's text or author")
        thread = (tuple((a, t) for a, t in replies), when)
        self._note(NoteStep(row, column, text, author, box, thread))

    def add_reply(
        self,
        row: int,
        column: int,
        text: str,
        *,
        author: str,
        when: datetime.datetime | None = None,
    ) -> None:
        """Reply to the threaded comment on a cell, as Excel's Reply adds one.

        Written as Excel writes a reply (capture ``reply_add``, Windows): a threaded comment
        with the thread's ``parentId`` after the thread's last reply, its author's person
        listed once by name as :meth:`add_comment` lists one, and in the thread's placeholder
        note a ``Reply:`` line with the text. The thread may be stored or added in this edit;
        replies are added in the order of the calls.

        Args:
            row: The cell's row, 1-based.
            column: The cell's column, 1-based.
            text: The reply's text.
            author: Its author's name.
            when: When it was written (``dT``, as :meth:`add_comment` takes it); ``None``: the
                clock at the save.

        Raises:
            ValueError: A cell off the grid; a text or an author holding a control character other
                than a tab or a line break, which a threaded comment's part cannot hold. At the
                save: a cell without a threaded comment.
        """
        _range_ref(row, column, row, column)
        refuse_unsafe(text, "a threaded comment's text")
        refuse_unsafe(author, "a threaded comment's author")
        self._replies.append(ReplyStep(row, column, text, author, when))

    def _note(self, step: NoteStep) -> None:
        """Add a note (or a thread's placeholder); a note replaces any the cell has."""
        _range_ref(step.row, step.column, step.row, step.column)
        same = [n for n in self._notes if (n.row, n.column) == (step.row, step.column)]
        if same and (step.thread is not None or any(n.thread is not None for n in same)):
            raise ValueError("a cell takes one threaded comment, and no note beside it")
        if step.thread is None:
            self._clear("notes", step.row, step.column, step.row, step.column)
        self._notes.append(step)

    def _areas(self, areas: Areas, what: str) -> list[tuple[int, int, int, int]]:
        boxes = [tuple(a) for a in areas]
        if not boxes:
            raise ValueError(f"a {what} needs a range")
        for box in boxes:
            if len(box) != 4:
                raise ValueError("an area is (first_row, first_column, last_row, last_column)")
            _range_ref(*box)
        return [(b[0], b[1], b[2], b[3]) for b in boxes]

    def add_data_validation(self, areas: Areas, validation: DataValidation) -> None:
        """Validate the cells of ``areas`` by a rule.

        The rule's fields are written as given, its ``sqref`` aside (``areas`` are its ranges,
        in order). Formulas are in file form, without ``=``, never parsed; a list of values is
        a quoted text (``'"Open,Closed"'``). Written as Excel saves a validation (capture
        ``add_parts``, both platforms): a ``<dataValidation>`` in ``<dataValidations>``, made in
        its place where the sheet has none, attributes in the schema's order with their
        defaults left out, a random revision id where the sheet declares the revision
        namespace; with ``extension``, in the Excel 2010 extension (``xm:f``, ``xm:sqref``), as
        Excel writes a rule whose formula refers to another sheet, which the caller knows.

        Raises:
            ValueError: No areas, an area off the grid, or a rule without a type.
        """
        boxes = self._areas(areas, "validation")
        if validation.type is None:
            raise ValueError("a validation needs a type")
        self._validations.append((boxes, validation))

    def add_sparkline_group(self, group: SparklineGroup) -> None:
        """Add a group of sparklines, written as given.

        Each of the group's ``sparklines`` is its data formula (file form, without ``=``, never
        parsed) and its cell (``"G2"``); splitting a range of data into one sparkline per cell
        is the caller's. Written as Excel saves a group its Create Sparklines dialog makes
        (capture ``sparkline_add``, both platforms): in the sheet's sparkline extension, made in
        its place among the sheet's other extensions where the sheet has none, before the groups
        the sheet has (a group added later before one added earlier), its attributes in the
        schema's order with their defaults left out, a random revision id where the sheet
        declares the revision namespace (``xr2``).

        Raises:
            ValueError: A group without sparklines, a sparkline's cell that is not one cell, or
                a cell given a sparkline twice (by this group or an earlier one); a cell that
                has a sparkline in the sheet is refused when the edit is read back or saved.
        """
        taken = {cell_ref(at) for g in self._sparklines for _, at in g.sparklines}
        if not group.sparklines:
            raise ValueError("a sparkline group needs a sparkline")
        for _, at in group.sparklines:
            key = cell_ref(at)
            if key is None:
                raise ValueError(f"a sparkline's place is one cell: {at!r}")
            if key in taken:
                raise ValueError(f"the cell {at} has a sparkline already")
            taken.add(key)
        self._sparklines.append(group)

    def freeze(self, rows: int, columns: int) -> None:
        """Freeze the first ``rows`` rows and ``columns`` columns, as View > Freeze Panes does.

        Written as Excel writes Freeze Panes from the sheet scrolled to A1 with the first cell
        below and right of the frozen part selected (capture ``freeze_ui``, alike on both
        platforms): in the sheet's
        first view, a frozen ``pane`` split there, a selection on each pane's first cell, and
        the view scrolled to A1. A pane or split the view holds is replaced. A later call
        replaces an earlier one.

        Args:
            rows: The rows frozen at the top, 0 or more.
            columns: The columns frozen at the left, 0 or more.

        Raises:
            ValueError: Both are 0 (nothing to freeze; :meth:`unfreeze` removes a frozen
                pane), or a count is negative or leaves no cell below or right of it.
        """
        if rows < 0 or columns < 0 or rows == columns == 0:
            raise ValueError("freeze at least one row or one column, none negative")
        if rows >= 1048576 or columns >= 16384:
            raise ValueError("a frozen part leaves cells below and right of it")
        self._panes = (rows, columns)

    def set_selection(self, areas: Areas, *, active_cell: tuple[int, int] | None = None) -> None:
        """Save the sheet's selection: the cells selected and the active cell.

        Written in the sheet's first view as Excel saves a selection (captures ``views``,
        ``freeze_ui``): on its active pane where it has frozen panes, the areas in ``sqref`` in
        the order given, the active cell in ``activeCell`` (and the index of the area holding
        it in ``activeCellId`` where not the first, as the file format says; not captured).
        A1 alone, Excel's default, leaves no selection. A later call replaces an earlier one.

        Args:
            areas: The areas selected, each ``(first_row, first_column, last_row,
                last_column)``, 1-based.
            active_cell: ``(row, column)`` inside one of them; ``None`` for the first cell of
                the first area, as the reader takes one not given.

        Raises:
            ValueError: No area, an area off the grid, or an active cell in none of them.
        """
        chosen = tuple((a[0], a[1], a[2], a[3]) for a in areas)
        if not chosen:
            raise ValueError("a selection of no cells")
        for a in chosen:
            _range_ref(*a)
        cell = active_cell if active_cell is not None else (chosen[0][0], chosen[0][1])
        if not any(a[0] <= cell[0] <= a[2] and a[1] <= cell[1] <= a[3] for a in chosen):
            raise ValueError(f"an active cell {cell!r} outside the cells selected")
        self._selection = (chosen, (cell[0], cell[1]))

    def unfreeze(self) -> None:
        """Remove the frozen pane or split of the sheet's first view, as Unfreeze Panes does.

        Written as Excel writes it (capture ``freeze_ui``): the pane and its selections go, the
        active pane's kept as the view's own selection unless it is A1.
        """
        self._panes = (0, 0)

    def set_autofilter(self, autofilter: xlio.AutoFilter | None) -> None:
        """Filter a range of the sheet, or (``None``) remove its filter, as Excel records one.

        Written as Excel writes an AutoFilter (capture ``filter_sort``, alike on both
        platforms): the sheet's ``autoFilter`` with each column's criteria (and a sort state
        inside it, where given), and the workbook's hidden ``_xlnm._FilterDatabase`` name for
        the range, which Excel keeps with every sheet filter and keeps when the filter is removed
        (capture ``filter_off``, both platforms, by keys and by the object model). Which rows
        the criteria hide is the caller's: hide them with :meth:`set_rows`, as Excel hides them.

        Args:
            autofilter: The filter, its range given, or ``None``.

        Raises:
            ValueError: A filter without a range.
        """
        if autofilter is not None and autofilter.ref is None:
            raise ValueError("an AutoFilter needs its range")
        self._autofilter = (autofilter,)
        if self._book is not None and autofilter is not None:
            absolute = re.sub(r"([A-Za-z]+)(\d+)", r"$\1$\2", autofilter.ref or "")
            text = f"{_quoted_sheet(self.name)}!{absolute}"
            self._book().apply(SetName("_xlnm._FilterDatabase", text, self.name, None, True))

    def set_sort_state(self, state: xlio.SortState | None) -> None:
        """Record the sort last applied to a range of the sheet, or (``None``) remove it.

        Written as Excel writes the sheet's own ``sortState`` after a sort (capture
        ``filter_sort``, both platforms; a sort of a filtered list through the object model
        too). The rows themselves are the caller's to move.

        Args:
            state: The sort state, or ``None``.
        """
        self._sort_state = (state,)

    def set_table_sort_state(self, table: str, state: xlio.SortState | None) -> None:
        """Record the sort last applied to a table of this sheet, or (``None``) remove it.

        Written in the table's part as Excel writes it when a person sorts a table (Data >
        Sort, or the table's filter button): its own ``sortState`` after its ``autoFilter``,
        the ``xlrd2`` namespace declared on it; the sheet's own ``sortState`` is left alone. The
        rows themselves are the caller's to move.

        Args:
            table: The table's name, case aside.
            state: The sort state, its range within the table, or ``None``.

        Raises:
            KeyError: The sheet has no table of that name.
            ValueError: A range outside the table's.
        """
        from xlio._clear import parse_box

        if self._find_table is None:
            raise ValueError("a sheet not from a package")
        part, _, box = self._find_table(self.name, table)
        if state is not None:
            ref = parse_box(state.ref)
            if ref is None or not (box[0] <= ref[0] and ref[2] <= box[2]
                                   and box[1] <= ref[1] and ref[3] <= box[3]):  # fmt: skip
                raise ValueError(f"the sort range {state.ref} is not within table {table!r}")
        self._table_sorts[part] = state

    def set_page_setup(self, change: PageSetupChange) -> None:
        """Change the sheet's page setup, margins, print options, headers and footers.

        Written as Excel writes them (capture ``page_setup``, alike on both platforms): the
        given properties in ``pageSetup`` (with ``orientation``, which Excel always writes),
        ``pageMargins``, ``printOptions`` and ``headerFooter``, and ``fitToPage`` in ``sheetPr``.
        What Excel takes from the machine's printer (a paper size, resolutions, a printer
        settings part) is not written. A later call's given fields replace an earlier one's.
        The print area and titles are names (:meth:`Workbook.set_name`).

        Args:
            change: The properties to set.
        """
        self._page = change if self._page is None else self._page.merged(change)

    def set_protection(self, protection: SheetProtection | None) -> None:
        """Protect the sheet, or (``None``) unprotect it, as Excel protects one.

        Written as Excel writes ``sheetProtection`` (capture ``protect``, alike on both
        platforms): the password's hash (:func:`xlio.password_hash` gives Excel's form) and
        each flag that differs from the schema's default. Cells' own ``locked`` and ``hidden``
        are the caller's (:class:`Change`). A later call replaces an earlier one.

        Args:
            protection: The protection, or ``None`` to remove the sheet's.
        """
        self._protection = (protection,)

    def refresh_pivot(self, name: str, refresh: PivotRefresh) -> str:
        """Refresh a pivot table of this sheet from its source, as Excel writes a refresh.

        Written as Excel writes a refresh, the same on both platforms (capture ``pivot_refresh``,
        Excel for Mac, and ``tests/captures/windows/pivot_refresh.tsv``, Excel for Windows): the
        cache definition (refresh stamps, record count, each field's number format and shared
        items with their flags), the records, the table's location, items and lines, and its cells
        with Excel's formats, the old range's cells the new one leaves removed. ``refresh`` is the
        computation's result (``xlrecalc.pivot.compute``'s, field for field) with the source it
        read; xlio computes nothing but the layout and the cache's flags.

        The tables it refreshes (the core subset):

        - a source range in the workbook, by its reference or by a table's or a defined name's
          (capture ``pivot_source``);
        - row and column fields, two or more data fields beside column fields (captures
          ``pivot_combos``, ``pivot_options``), or none on an axis (capture ``pivot_shapes``);
        - sum, count, average, max and min (capture ``pivot_fields``), data fields shown as another
          value, fields sorted by a data field's values, and subtotals by function (capture
          ``pivot_options``);
        - compact layout, with the outline flag or without (capture ``pivot_build``), or tabular
          form (capture ``pivot_tabular``; dates and numbers on its rows with their field's number
          format, capture ``pivot_tabular_formats``; a subtotal of a date or number, whose label is
          its formatted text, refused);
        - automatic subtotals on, off or at the bottom, grand totals on or off (capture
          ``pivot_totals``);
        - dates and numbers grouped by ranges (``refresh.groups``; capture ``pivot_group``) or by
          hand, a grouping the source no longer fits removed as Excel removes it (capture
          ``pivot_group_changes``);
        - page fields showing every item, one or several (captures ``pivot_pages``,
          ``pivot_filters``, ``pivot_shapes``), and items hidden (capture ``pivot_filters``);
        - the values field on the rows (captures ``pivot_layouts``, ``pivot_shapes``);
        - items in their manual order or sorted by themselves (capture ``pivot_fields``);
        - formats of the table's own (``<formats>``, kept and laid on the cells they cover:
          ``tests/files/pivot_formats``; the other shapes refused by name);
        - a source that renamed a header or gained a column (``refresh.source`` naming other fields
          than the cache's: the cache's fields rebuilt to the source's columns, each matched to the
          old field of its name whatever the case, an old field no column names leaving the table
          with its place on an axis, its data field and the formats naming it, a new column a field
          on no axis, every index renumbered; capture ``pivot_source_change``);
        - slicers and timelines filtering it (captures ``pivot_slicers``, ``pivot_slicer_states``:
          below).

        A table that would grow over a cell holding a value is not drawn, as Excel does it (capture
        ``pivot_spill``, both platforms): its top-left cell holds ``#SPILL!`` with the extent it
        needed, the old range's other cells are removed, its location is that one cell, and the
        cache, items and lines are the refresh's all the same.

        A slicer's cache, not the table, says which items of its field are shown
        (:attr:`xlio.Workbook.slicer_caches`), and a timeline's which dates: compute the refresh
        with them, giving the items of each such field in ``refresh.items`` and
        ``refresh.shared_items``, on an axis or not. A slicer none of whose chosen items the source
        still holds shows all. A refresh that shows or hides an item against its slicer is refused.
        The slicers' items are written as Excel sorts and marks them (a new item not chosen while
        some are, one gone no longer chosen, those without data under the tables' other filters
        last), the timelines' bounds and the tables' date filters moved. A slicer may be on a
        grouped field, or on groups the table does not show (capture ``pivot_grouped_slicers``).
        Beside a filter by label or date the refresh gives the records it keeps
        (``refresh.kept_records``); one by value or Top 10 marks no item (capture
        ``pivot_slicer_filters``).

        The conditional formats of the table's fields stay as they are, and apply where their cells
        are now: to the values of the fields or items they name, new items among them where a rule
        is for a field. One on no cell stays, without a range; one naming only items the cache drops
        goes. The sheet's other rules no longer cover the cells of the table's values (captures
        ``pivot_conditions`` and ``pivot_conditions_more``).

        A calculated item (``xlio.PivotTable.calculated_items``) is given among its field's
        items and shared items, its place and name kept, its cells computed by the caller; its
        formula is written as ``refresh.calculated_items`` gives it, in the form Excel rewrites it
        to, and the solve order stays (capture ``pivot_calc_items``, both platforms). Refused is
        what Excel refuses to refresh beside a calculated item: an average, standard deviation or
        variance, two data fields of one field, its field on the page axis and subtotals by
        function.

        Args:
            name: The pivot table's name, case aside.
            refresh: What the refresh gives.

        Returns:
            The table's new range (``A3:F8``; one cell when it could not be drawn).

        Raises:
            KeyError: The sheet has no pivot table of that name.
            ValueError: A pivot table outside the core subset (the message names what), or a
                ``refresh`` that does not fit its fields, or one of more than 5,000,000 value
                cells, the empty ones counted, or a table refreshed or changed in this edit, then
                given or cleared conditional formats (save the package first).
        """
        if self._find_pivot is None:
            raise ValueError("a sheet not from a package")
        step = self._find_pivot(self.name, name, False)
        ((step, refresh),) = _slicers_applied([(step, refresh)], self._edit_platform)
        with _all_or_nothing([self]):
            kept, renewed = _off([step])
            out = self._refresh(step._replace(kept=kept, renewed=renewed), refresh)
        self._drop_views(step)
        return out

    def _drop_views(self, step: _PivotStep) -> None:
        """Remove the slicers and timelines of the fields a refresh's source lost."""
        package = self._package
        if not step.gone or package is None or package._reading is None:
            return
        for cache in step.gone:
            slicer = isinstance(cache, xlio.SlicerCache)
            kind = _slicer_parts.SLICER if slicer else _slicer_parts.TIMELINE
            views = [(s.name, v.name) for s in package._reading.sheets if s.kind == "worksheet"
                     for v in (s.slicers if slicer else s.timelines)
                     if v.cache.casefold() == cache.name.casefold()]  # fmt: skip
            for k, (sheet, name) in enumerate(views):
                part = cache.part if k == len(views) - 1 else None
                package.sheet(sheet)._views.append(_slicer_parts.RemoveView(kind, name, part))
            names = [n.name.casefold() for n in package._reading.defined_names]
            if cache.name.casefold() in names:
                package._books().apply(DeleteName(cache.name))

    def _vacate(self, step: _PivotStep) -> None:
        """Empty the cells of the pivot table of ``step``, its page fields' too, before a move."""
        for b in _own_boxes(step.table):
            for r in range(b[0], b[2] + 1):
                for c in range(b[1], b[3] + 1):
                    self._cells[r, c] = Blank(0)
        self._steps += [MergeStep("unmark", m) for m in step.merges]

    def _filled(self, row: int, column: int) -> bool:
        """Whether a cell holds a value or a formula, after the edits made to it."""
        return bool(self._holding((row, column, row, column)))

    def _holding(self, box: Box) -> list[tuple[int, int]]:
        """The cells of ``box`` holding a value or a formula, after the edits made to them."""
        assert self._stored_cells is not None
        top, left, bottom, right = box
        pending = {at: cell for at, cell in self._cells.items() if not isinstance(cell, Restyle)
                   and top <= at[0] <= bottom and left <= at[1] <= right}  # fmt: skip
        return [at for at in self._stored_cells(self.name, ref_of(box)) if at not in pending] + [
            at for at, cell in pending.items()
            if isinstance(cell, Edit) and (cell.value is not None or cell.formula is not None)
        ]  # fmt: skip

    def _check_room(self, box: Box, own: Sequence[Box]) -> None:
        """Refuse a pivot table moved over another table, merged cells or a value.

        ``own``: its boxes before the move, on this sheet, which it leaves.
        """
        assert self._pivot_room is not None
        assert self._stored_cells is not None
        boxes = [b for b in self._pivot_room(self.name).boxes if b not in own]
        taken = [b for b in (*boxes, *(a.box for a in self._pivot_adds),
                             *(t.box for t in self._tables), *(c.box for c in self._table_copies))
                 if _overlaps(b, box)]  # fmt: skip
        if taken:
            raise ValueError(f"a pivot table at {ref_of(box)} would cover {ref_of(taken[0])}")
        filled = self._holding(box)
        if filled:
            raise ValueError(f"a pivot table at {ref_of(box)} over a value in "
                             f"{ref_of((*filled[0], *filled[0]))}")  # fmt: skip

    def _refresh(
        self, step: _PivotStep, refresh: PivotRefresh, left: Sequence[Box] | None = None
    ) -> str:
        """Refresh the pivot table of ``step``, and its cache where ``step.writes_cache``.

        ``left``: moved here, the boxes it left on this sheet, vacated.
        """
        from xlio._clear import parse_box

        if self._styles is None or self._stored_cells is None:
            raise ValueError("a sheet not from a package")
        table = step.table
        if self._late.get(step.part):
            raise ValueError(f"pivot table {table.name!r} has conditional formats changed since it "
                             "was refreshed: save the package first")  # fmt: skip
        if step.down and (box := parse_box(table.location.ref)) is not None:
            ref = _range_ref(box[0] + step.down, box[1], box[2] + step.down, box[3])
            place = dataclasses.replace(table.location, ref=ref)
            table = dataclasses.replace(table, location=place)
        refresh = normal_lines(table, refresh)
        _check_pivot(table, refresh, step.driven)
        options = step.options or _Options()
        if options.blank and step.formats:
            raise ValueError("a pivot table with blank lines after items and formats of its "
                             "own (not modeled yet)")  # fmt: skip
        refresh, at, merges = _laid_out(table, refresh, options, step.date1904)
        old = parse_box(step.table.location.ref) or (at.top, at.left, at.top, at.left)
        new = (at.top, at.left, at.bottom, at.right)
        if left is not None:
            first = min([at.top, *(r for r, _ in at.cells)])  # the page fields' rows included
            if first < 1:
                raise ValueError(f"a pivot table at {ref_of(new)}, whose page fields need "
                                 f"{at.pages + 1} rows above it")  # fmt: skip
            wide = max([at.right, *(c for _, c in at.cells)])
            self._check_room(moved((first, at.left, at.bottom, wide), 0, 0), left)
            old = new
        new_ref = _range_ref(*new)
        grown = [(r, c) for r, c in self._holding(new)
                 if not (old[0] <= r <= old[2] and old[1] <= c <= old[3])]  # fmt: skip
        # a new page field's cells too, and once they kept the table from being drawn (capture
        # pivot_field_moves, above_filter); pushed down, it collapses there (pivot_blocked)
        if step.edits or ":" not in step.table.location.ref:
            own = [b for b in (parse_box(m) for m in step.merges) if b is not None]
            own += _own_boxes(step.table)
            above = [p for p in at.cells if p[0] < new[0]
                     and not any(b[0] <= p[0] <= b[2] and b[1] <= p[1] <= b[3] for b in own)
                     and self._filled(*p)]  # fmt: skip
            grown += above
        styles = self._styles()._edit
        base = styles.records["cellXfs"][0] if styles.records["cellXfs"] else "<xf/>"
        covered: dict[tuple[int, int], list[tuple[int, frozenset[str]]]] = {}
        if not (table.preserve_formatting or step.edits):  # "Preserve cell formatting on update"
            # off: a refresh drops the table's formats (capture pivot_table_options)
            step = step._replace(formats=(), drops_formats=True)
        if step.formats and not grown:
            covered = cell_formats(table, refresh, at, step.formats, step.drops_missing)
            if any(d >= len(styles.records["dxfs"]) for ds in covered.values() for d, _ in ds):
                raise ValueError("a pivot format whose differential format the workbook lacks")
        if step.conditions:
            held = _pivot_conditions.placed(table, refresh, at, step.conditions)
            if grown:
                held = _pivot_conditions.collapsed(held, at)
            step = step._replace(ruled={**step.ruled, **held})
        if grown:  # not drawn: #SPILL! at the top left, the old range's cells removed
            spill = SpillAt(new[2] - new[0], new[3] - new[1])
            # its page fields' too (capture pivot_conditions_edges, case room_page)
            for b in (old, *(_own_boxes(step.table)[1:] if left is None else ())):
                for r in range(b[0], b[2] + 1):
                    for c in range(b[1], b[3] + 1):
                        self._cells[r, c] = Blank(0)
            number_format = (table.data_fields[0].number_format or 0) if table.data_fields else 0
            style = styles._index("cellXfs", _pivot_xf(base, "value", 0, number_format))
            self._cells[new[0], new[1]] = Edit(None, ("e", spill), style=style)
            at = dataclasses.replace(at, bottom=at.top, right=at.left, header_row=0, data_row=0,
                                     data_column=0, cells={})  # fmt: skip
            when = refresh.refreshed or _fresh.now()
            self._pivot_steps.append(step._replace(refresh=refresh, layout=at, when=when))
            self._uncover(self._pivot_steps[-1])
            return ref_of((new[0], new[1], new[0], new[1]))
        lines = table_borders(table, refresh, at) if draws_borders(table) else {}
        for at_cell, laid in covered.items():  # the formats' fonts, fills and borders added in
            # the records' order, as Excel adds them (capture pivot_source_change, fmt_ins)
            _, role, level, number_format = at.cells.get(at_cell) or (None, "plain", 0, 0)
            first_xf = _pivot_xf(base, role, level, number_format)
            first_xf = bordered(styles, first_xf, lines.get(at_cell), self._edit_platform)
            for dxf, outer in laid:
                first_xf = restyle(styles, first_xf, styles.records["dxfs"][dxf], outer)
        # page fields alone: a refresh leaves what stood below them (capture pivot_shapes)
        fields = (*table.row_fields, *table.column_fields)
        bare = bool(table.page_fields) and not (fields or table.data_fields or step.edits)
        for r in range(min(old[0], new[0]), max(old[2], new[2]) + 1):
            for c in range(min(old[1], new[1]), max(old[3], new[3]) + 1):
                inside = (old[0] <= r <= old[2] and old[1] <= c <= old[3]) or (
                    new[0] <= r <= new[2] and new[1] <= c <= new[3])  # fmt: skip
                if not inside or bare:
                    continue
                found = at.cells.get((r, c))
                dxfs = covered.get((r, c))
                if found is None and not dxfs and (r, c) not in lines:
                    self._cells[r, c] = Blank(0)
                    continue
                value, role, level, number_format = found or (None, "plain", 0, 0)
                xf = _pivot_xf(base, role, level, number_format)
                # an empty table's placeholder has its borders with a style too
                sides = frame_sides(level) if role == "frame" else lines.get((r, c))
                xf = bordered(styles, xf, sides, self._edit_platform)
                for dxf, outer in dxfs or ():  # the table's own formats (_pivot_formats)
                    xf = restyle(styles, xf, styles.records["dxfs"][dxf], outer)
                style = styles._index("cellXfs", xf)
                if found is None:
                    self._cells[r, c] = Blank(style)
                else:
                    self.set(r, c, value, style=style)
        place = table.location
        if at.pages < place.rows_per_page or step.down:  # a page field that left
            # (pivot_group_changes), or one that came and pushed the table down
            for r in range(max(1, old[0] - 1 - place.rows_per_page), old[0] - 1):
                for c in range(old[1], old[1] + 3 * max(place.columns_per_page, 1) - 1):
                    self._cells[r, c] = Blank(0)
        for (r, c), (value, role, level, number_format) in at.cells.items():
            if r < new[0]:  # the page fields above the table (capture pivot_filters)
                xf = _pivot_xf(base, role, level, number_format)
                xf = bordered(styles, xf, lines.get((r, c)), self._edit_platform)
                for dxf, outer in covered.get((r, c), ()):  # type all (pivot_formats_pages)
                    xf = restyle(styles, xf, styles.records["dxfs"][dxf], outer)
                self.set(r, c, value, style=styles._index("cellXfs", xf))
        # the table's merged labels: the old ones undone, the new ones made (their cells written
        # above)
        self._steps += [MergeStep("unmark", m) for m in step.merges]
        self._steps += [MergeStep("mark", m) for m in merges]
        when = refresh.refreshed or _fresh.now()
        self._pivot_steps.append(step._replace(refresh=refresh, layout=at, when=when))
        self._uncover(self._pivot_steps[-1])
        self._title(table, at)
        return new_ref

    def _uncover(self, step: _PivotStep) -> None:
        """Take a table's values out of the sheet's own rules added before, as stored ones."""
        values = _value_cells(step)
        if values is None or step.carried is not None:  # moved: none lies there (_check_rules)
            return
        for f in self._formats:
            if f.table is None:
                f.areas = _pivot_conditions.uncovered(f.areas, values)
        self._formats = [f for f in self._formats if f.areas]

    def _check_rules(self, box: Box, table: str) -> None:
        """Refuse to move pivot table ``table`` over or off this edit's own rules in ``box``."""
        if any(_overlaps(b, box) for f in self._formats if f.table is None for b in f.areas):
            raise ValueError(f"pivot table {table!r} moved where this edit added a conditional "
                             "format: save the package first")  # fmt: skip

    def _title(self, table: xlio.PivotTable, at: Any) -> None:
        """The sheet's print titles as the table's "Set print titles" sets them, where it is on.

        Its label columns and its header rows (capture ``pivot_table_options``).
        """
        if not table.print_titles or self._package is None or not (at.data_column and at.data_row):
            return
        from xlio._clear import _letters

        columns = f"${_letters(at.left)}:${_letters(at.left + at.data_column - 1)}"
        rows = f"${at.top}:${at.top + at.data_row - 1}"
        sheet = _quoted_sheet(self.name)
        titles = f"{sheet}!{columns},{sheet}!{rows}"
        held = next((xml.sax.saxutils.unescape(n.text)
                     for n in self._package.book._edit.model.names
                     if n.name == "_xlnm.Print_Titles" and n.sheet is not None
                     and n.sheet.name == self.name), None)  # fmt: skip
        if held != titles:
            self._package.book.set_name("Print_Titles", titles, sheet=self.name)

    def add_slicer(
        self,
        field: str,
        tables: Sequence[tuple[str, str]],
        refreshes: Mapping[tuple[str, str], PivotRefresh],
        *,
        box: DrawingBox,
        name: str | None = None,
        caption: str | None = None,
        column_count: int = 1,
        row_height: float | None = None,
        style: str | None = None,
        sort_order: SlicerSort = "ascending",
        cross_filter: CrossFilter = "showItemsWithDataAtTop",
        show_missing: bool = True,
    ) -> xlio.Slicer:
        """Put a slicer of a pivot table's field on this sheet, with a slicer cache of its own.

        As Insert Slicer does (capture ``pivot_slicer_edits``, Excel for Windows): the cache's part
        and its defined name, the view and its shape in the sheet's drawing, and the field's items
        in the pivot cache and the tables, which a field on no axis has none of. It comes with the
        items the tables show chosen, an item hidden or a page field's one item its choice, and the
        items without data under the tables' other filters marked and last.

        Args:
            field: The field, by its name in the pivot cache; one grouping adds too (``Months
                (Date)``), whose items are its groups.
            tables: The pivot tables it filters, one at least, each its sheet's name and its own,
                all on one pivot cache. They show the same items of the field.
            refreshes: Each table's refresh, computed over :meth:`xlio.PivotCache.records` with the
                field's items and shared items given, on an axis or not, and those of the tables
                another slicer connects them with.
            box: Where it is, measured by the caller (Excel makes one 1,828,800 EMUs wide and
                2,524,125 high, anchored by two cells, ``edit_as="oneCell"``).
            name: Its name; ``None``: the field's, numbered where taken (``Region 1``).
            caption: Its header's text; ``None``: the field's name.
            column_count: Its buttons' columns.
            row_height: The height of its buttons in points; ``None``: Excel's, 19.
            style: Its slicer style's name; ``None``: the workbook's default.
            sort_order: How it sorts its items.
            cross_filter: How it shows items without data.
            show_missing: Items gone from the source are shown.

        Returns:
            The slicer as the reader gives it: its name and its cache's.

        Raises:
            KeyError: No such pivot table.
            ValueError: A field the cache lacks, or one a slicer of these tables is on already,
                which Excel refuses; a name taken by another slicer or
                timeline; tables on two pivot caches, or that show other items; or what
                :meth:`Workbook.set_slicer_items` refuses of the refreshes.
        """
        if column_count < 1 or (row_height is not None and row_height <= 0):
            raise ValueError("a slicer needs one column of buttons at least, of some height")
        view = xlio.Slicer(
            name or "", "", caption if caption is not None else field,
            19.0 if row_height is None else row_height, column_count, style=style,
        )  # fmt: skip
        cache = xlio.SlicerCache("", field, None, sort_order=sort_order, cross_filter=cross_filter,
                                 show_missing=show_missing)  # fmt: skip
        return cast(xlio.Slicer, self._add_view(view, cache, tables, refreshes, box))

    def add_timeline(
        self,
        field: str,
        tables: Sequence[tuple[str, str]],
        refreshes: Mapping[tuple[str, str], PivotRefresh],
        *,
        box: DrawingBox,
        name: str | None = None,
        caption: str | None = None,
        level: int = 2,
        style: str | None = None,
    ) -> xlio.Timeline:
        """Put a timeline of a pivot table's date field on this sheet, with a cache of its own.

        As Insert Timeline does (capture ``pivot_slicer_edits``, Excel for Windows), with every date
        chosen: :meth:`Workbook.set_timeline_selection` chooses others, once this is saved. The
        date it is scrolled to, which Excel takes from its width, is not written.

        Args:
            field: The field, by its name in the pivot cache; it holds dates alone.
            tables: The pivot tables it filters, as :meth:`add_slicer` takes them.
            refreshes: Their refreshes, likewise.
            box: Where it is, measured by the caller (Excel makes one 3,333,750 EMUs wide and
                1,371,600 high).
            name: Its name; ``None``: the field's, numbered where taken.
            caption: Its header's text; ``None``: the field's name.
            level: The periods it shows: 0 years, 1 quarters, 2 months, 3 days.
            style: Its timeline style's name; ``None``: the workbook's default.

        Returns:
            The timeline as the reader gives it: its name and its cache's.

        Raises:
            KeyError: No such pivot table.
            ValueError: A field holding other values than dates, or anything
                :meth:`add_slicer` refuses.
        """
        if level not in range(4):
            raise ValueError(f"a timeline's periods are 0 to 3, not {level}")
        view = xlio.Timeline(name or "", "", caption if caption is not None else field, level,
                             level, style=style)  # fmt: skip
        cache = xlio.TimelineCache("", field, None)
        return cast(xlio.Timeline, self._add_view(view, cache, tables, refreshes, box))

    def _add_view(
        self,
        view: xlio.Slicer | xlio.Timeline,
        cache: xlio.SlicerCache | xlio.TimelineCache,
        tables: Sequence[tuple[str, str]],
        refreshes: Mapping[tuple[str, str], PivotRefresh],
        box: DrawingBox,
    ) -> xlio.Slicer | xlio.Timeline:
        """A slicer or a timeline, its names and its cache's made, added."""
        package = self._package
        if package is None or self._drawing_ids is None:
            raise ValueError("a sheet not from a package")
        if not tables:
            raise ValueError("a slicer or a timeline filters one pivot table at least")
        steps = [package._pivot_step(*key, True) for key in tables]
        first = steps[0]
        field = next((f for f in first.table.cache.fields if f.name == cache.source_name), None)
        if len({s.cache for s in steps}) > 1:
            raise ValueError("a slicer or a timeline of tables on two pivot caches")
        if field is None or field.formula is not None or not (
                field.database_field or is_grouped(field)):  # fmt: skip
            raise ValueError(f"no field {cache.source_name!r} with records in the pivot cache")
        if isinstance(cache, xlio.TimelineCache) and is_grouped(field):
            raise ValueError(f"a timeline of field {field.name!r}, whose items are groups")
        keys = {(s.sheet, s.table.name) for s in steps}
        sliced = isinstance(cache, xlio.SlicerCache)
        stored: tuple[xlio.SlicerCache | xlio.TimelineCache, ...] = (
            first.slicers if sliced else first.timelines)  # fmt: skip
        if any(c.source_name == field.name and keys & set(c.tables) for c in stored):
            raise ValueError(f"field {field.name!r} of these pivot tables has a "
                             f"{'slicer' if sliced else 'timeline'} already")  # fmt: skip
        kind = _slicer_parts.SLICER if sliced else _slicer_parts.TIMELINE
        caches, views = package._driver_names()
        if view.name and view.name.casefold() in views:
            raise ValueError(f"a slicer or a timeline named {view.name!r} is in the workbook")
        named = _slicer_parts.unique(_slicer_parts.cache_name(kind, field.name), caches)
        pending = [v for s in package._sheets.values() for v in s._views]
        adding = [v for v in pending if isinstance(v, _slicer_parts.AddView)]
        number = first.table.cache.pivot_cache_id
        if number is None:
            number = next((v.cache.pivot_cache_id for v in adding if v.pivot_cache == first.cache),
                          None)  # fmt: skip
        while number is None or (number == 0):
            number = _fresh.random_below(2**31)
        part = package._edit.free_name(kind.cache_pattern)
        while part in {v.cache.part for v in adding}:
            digits = re.search(r"(\d+)\.xml$", part)
            assert digits is not None
            part = kind.cache_pattern.format(int(digits[1]) + 1)
        where = tuple((s.sheet, s.table.name) for s in steps)
        given = next((r for k, r in refreshes.items()
                      if (k[0].casefold(), k[1].casefold())
                      == (where[0][0].casefold(), where[0][1].casefold())), None)  # fmt: skip
        if given is None:
            raise ValueError(f"pivot table {where[0][1]!r} on sheet {where[0][0]!r} needs its "
                             "refresh")  # fmt: skip
        new: xlio.SlicerCache | xlio.TimelineCache
        if isinstance(cache, xlio.SlicerCache):
            items = _shown_items(first.table, given, field)
            new = dataclasses.replace(
                cache, name=named, pivot_cache_id=number, tables=where, items=items, part=part,
                custom_list_sort=first.table.custom_list_sort,
            )  # fmt: skip
        else:
            dates = [v for v in given.source.get(field.name, ()) if v is not None]
            moments = [v for v in dates if isinstance(v, datetime.datetime)]
            if not moments or len(moments) < len(dates):
                raise ValueError(f"a timeline of field {field.name!r}, which holds other values "
                                 "than dates")  # fmt: skip
            new = dataclasses.replace(cache, name=named, pivot_cache_id=number, tables=where,
                                      bounds=_slicer_write._bounds(moments), part=part)  # fmt: skip
        package.book._edited(where, refreshes, changed=new)
        chosen = view.name or _slicer_parts.unique(field.name, views, " ")
        view = dataclasses.replace(view, name=chosen, cache=named)
        shape = max([self._drawing_ids(), *(p.id for p in self._pictures), 1]) + 1
        added = _slicer_parts.AddView(kind, view, new, first.cache, first.table.custom_list_sort,
                                      box, shape)  # fmt: skip
        self._views.append(added)
        self._pictures.append(
            ShapeStep(box, shape, lambda uid: _slicer_parts.shape_xml(added, uid))
        )
        package._books().apply(SetName(named, "#N/A"))
        return view

    def set_slicer(self, name: str, slicer: xlio.Slicer, *, box: DrawingBox | None = None) -> None:
        """Change a slicer of this sheet: its name, caption, style, header, columns and place.

        As its tab and its settings do (capture ``pivot_slicer_settings``). What it shows is its
        cache's: :meth:`Workbook.set_slicer_items`, :meth:`Workbook.set_slicer_cache`.

        Args:
            name: The slicer's name, case aside.
            slicer: The slicer as the reader gives it (``xlio.Sheet.slicers``), what changes
                replaced.
            box: Its new place and size, measured by the caller as for :meth:`add_slicer`;
                ``None``: where it is.

        Raises:
            KeyError: No such slicer on the sheet.
            ValueError: Another cache, a name another slicer or timeline has, no column or no
                height of its buttons, or a slicer changed already in this edit.
        """
        self._set_view("slicer", name, slicer, box)

    def set_timeline(
        self, name: str, timeline: xlio.Timeline, *, box: DrawingBox | None = None
    ) -> None:
        """Change a timeline of this sheet: its name, caption, style, periods, boxes and place.

        As its tab does (capture ``pivot_slicer_settings``). The dates chosen are its cache's:
        :meth:`Workbook.set_timeline_selection`.

        Args:
            name: The timeline's name, case aside.
            timeline: The timeline as the reader gives it (``xlio.Sheet.timelines``), what changes
                replaced: its ``level`` and its four parts shown among them.
            box: Its new place and size, measured by the caller; ``None``: where it is.

        Raises:
            KeyError: No such timeline on the sheet.
            ValueError: Another cache, a name another slicer or timeline has, a level other than 0
                to 3, or a timeline changed already in this edit.
        """
        self._set_view("timeline", name, timeline, box)

    def _set_view(
        self, what: str, name: str, view: xlio.Slicer | xlio.Timeline, box: DrawingBox | None
    ) -> None:
        """A slicer or a timeline of this sheet changed to ``view``, at ``box`` where given."""
        package = self._package
        if package is None:
            raise ValueError("a sheet not from a package")
        _, names = package._driver_names()
        assert package._reading is not None
        stored = package._reading
        here = stored[self.name] if self.name in [s.name for s in stored.sheets] else None
        views: Sequence[Any] = () if here is None else (
            here.slicers if what == "slicer" else here.timelines)  # fmt: skip
        held = next((v for v in views if v.name.casefold() == name.casefold()), None)
        if held is None:
            raise KeyError(f"no {what} named {name!r} on sheet {self.name!r}")
        if any(v.before.name == held.name if isinstance(v, _slicer_parts.SetView)
               else isinstance(v, _slicer_parts.RemoveView) and v.name == held.name
               for v in self._views):  # fmt: skip
            raise ValueError(f"the {what} {held.name!r} is changed already: save the package first")
        if view.cache != held.cache:
            raise ValueError(f"the {what} {held.name!r} on another cache: it shows its own")
        if not view.name or (view.name.casefold() != held.name.casefold()
                             and view.name.casefold() in names):  # fmt: skip
            raise ValueError(f"a slicer or timeline is named {view.name!r} already"
                             if view.name else f"a {what} without a name")  # fmt: skip
        if isinstance(view, xlio.Slicer):
            if view.column_count < 1 or view.row_height <= 0:
                raise ValueError("a slicer needs one column of buttons at least, of some height")
        elif not 0 <= view.level <= 3:
            raise ValueError(f"a timeline's level {view.level}, 0 to 3")
        kind = _slicer_parts.SLICER if what == "slicer" else _slicer_parts.TIMELINE
        self._views.append(_slicer_parts.SetView(kind, held, view, box))

    def remove_slicer(
        self, name: str, refreshes: Mapping[tuple[str, str], PivotRefresh] | None = None
    ) -> dict[tuple[str, str], str]:
        """Remove a slicer of this sheet, and its cache where no other slicer shows it.

        As Delete does (capture ``pivot_slicer_edits``, Excel for Windows). Each pivot table the
        cache filtered keeps the items shown where the field is on its rows, its columns or its page
        area, and shows every record again where it is on none of them.

        Args:
            name: The slicer's name (``Slicer.name``), case aside.
            refreshes: The refresh of each table with the field on no axis, as
                :meth:`Workbook.set_slicer_tables` needs it for one no longer connected.

        Returns:
            Each refreshed table's new range, by the keys of ``refreshes``.

        Raises:
            KeyError: The sheet has no slicer of that name.
            ValueError: A refresh left out, or one refused; a slicer over a data model or a table.
        """
        return self._remove_view("slicer", name, refreshes or {})

    def remove_timeline(
        self, name: str, refreshes: Mapping[tuple[str, str], PivotRefresh] | None = None
    ) -> dict[tuple[str, str], str]:
        """Remove a timeline of this sheet, as :meth:`remove_slicer` does a slicer.

        Each pivot table keeps the date filter, which applies while the field is on one of its axes.

        Args:
            name: The timeline's name (``Timeline.name``), case aside.
            refreshes: The refreshes, as :meth:`remove_slicer` needs them.

        Returns:
            Each refreshed table's new range, by the keys of ``refreshes``.

        Raises:
            KeyError: The sheet has no timeline of that name.
            ValueError: As :meth:`remove_slicer`.
        """
        return self._remove_view("timeline", name, refreshes or {})

    def _remove_view(
        self, what: str, name: str, refreshes: Mapping[tuple[str, str], PivotRefresh]
    ) -> dict[tuple[str, str], str]:
        package = self._package
        if package is None:
            raise ValueError("a sheet not from a package")
        package._driver_names()
        assert package._reading is not None
        reading = package._reading

        def views(sheet: xlio.Sheet) -> Sequence[xlio.Slicer | xlio.Timeline]:
            return sheet.slicers if what == "slicer" else sheet.timelines

        here = views(reading[self.name]) if self.name in [s.name for s in reading.sheets] else ()
        view = next((v for v in here if v.name.casefold() == name.casefold()), None)
        gone = {(s.name, v.name.casefold()) for s in package._sheets.values() for v in s._views
                if isinstance(v, _slicer_parts.RemoveView)}  # fmt: skip
        if view is None or (self.name, view.name.casefold()) in gone:
            raise KeyError(f"no {what} named {name!r} on sheet {self.name!r}")
        kind = _slicer_parts.SLICER if what == "slicer" else _slicer_parts.TIMELINE
        others = [v for s in reading.sheets if s.kind == "worksheet" for v in views(s)
                  if v.cache.casefold() == view.cache.casefold() and v != view
                  and (s.name, v.name.casefold()) not in gone]  # fmt: skip
        out: dict[tuple[str, str], str] = {}
        part = None
        if not others:
            cache = package.book._cache(what, view.cache)
            out = package.book._retabled(cache, (), refreshes, removing=what)
            part = cache.part
            if any(n.name.casefold() == cache.name.casefold() for n in reading.defined_names):
                package._books().apply(DeleteName(cache.name))
        elif refreshes:
            raise ValueError(f"refreshes for the {what} {name!r}, whose cache stays")
        self._views.append(_slicer_parts.RemoveView(kind, view.name, part))
        return out

    def add_pivot_table(
        self,
        source: str,
        refresh: PivotRefresh,
        *,
        row: int,
        column: int,
        rows: Sequence[str] = (),
        columns: Sequence[str] = (),
        pages: Sequence[str] = (),
        values: Sequence[tuple[str, BuildFunction] | xlio.DataField],
        fields: Mapping[str, xlio.PivotField] = {},
        form: Literal["compact", "outline", "tabular"] = "compact",
        values_axis: Literal["columns", "rows"] = "columns",
        values_position: int | None = None,
        row_grand_totals: bool = True,
        column_grand_totals: bool = True,
        empty_text: str | None = None,
        show_empty: bool = True,
        error_text: str | None = None,
        merge_labels: bool = False,
        style: str | xlio.PivotStyleInfo = "PivotStyleLight16",
        calculated_fields: Mapping[str, str] | None = None,
        filters: Sequence[xlio.PivotFilter] = (),
        multiple_field_filters: bool = False,
        show_values_row: bool = False,
        autofit_columns: bool = True,
        preserve_formatting: bool = True,
        show_field_headers: bool = True,
        show_expand_buttons: bool = True,
        show_tooltips: bool = True,
        classic_layout: bool = False,
        enable_show_details: bool = True,
        sort_field_list: bool = False,
        custom_list_sort: bool = True,
        pages_per_line: int = 0,
        pages_over_then_down: bool = False,
        compact_indent: int = 1,
        print_expand_buttons: bool = False,
        print_titles: bool = False,
        repeat_labels_on_pages: bool = True,
        alt_title: str | None = None,
        alt_text: str | None = None,
        auto_refresh: bool | None = None,
        refresh_on_load: bool | None = None,
        save_data: bool | None = None,
        missing_items_limit: int | None = None,
        share_cache_with: tuple[str, str] | None = None,
        name: str | None = None,
    ) -> str:
        """Make a pivot table of a range, a table or a name, as the Insert > PivotTable dialog does.

        Every shape :meth:`refresh_pivot` refreshes, written as Excel for Windows writes a
        table it makes (``tests/captures/windows/pivot_create.tsv``; Excel for Mac's
        AppleScript makes none): its own cache (a definition and its records, related from
        the workbook and listed in its ``pivotCaches`` with the next ``cacheId``), the table
        part related from this sheet, made by the dialog (``createdVersion`` 8), data fields
        with their source field's number format, named as Excel names fields added in turn
        (``Sum of Amount``, ``Count of Amount2`` for the same field again; captures
        ``pivot_refresh`` and ``pivot_combos``; the other functions' words, ``Product``,
        ``Count``, ``StdDev``, ``StdDevp``, ``Var``, ``Varp``: capture
        ``pivot_build_options``), two or more of them as the values field, last among the
        column fields unless placed otherwise; page fields above the table, which moves down
        when the rows above it cannot hold them (captures ``pivot_pages``); the settings
        given, as Excel writes them (capture ``pivot_build_options``: Excel for Windows
        builds each by the object model, alike); the cache, items, lines and cells then
        written as :meth:`refresh_pivot` writes a refresh. Excel also fits the table's
        columns to their contents; the widths are the caller's (:meth:`set_columns`). Excel
        names a table ``PivotTableN`` by a count kept while it runs (capture ``pivot_join``: its
        nine cases' tables are ``PivotTable1`` to ``PivotTable9``); here ``name=None`` takes the
        first such name no pivot table of the workbook holds.

        A page field shows the items ``refresh`` leaves shown: all of them, one (Excel's
        chosen item, written without hidden items), or several (the field's multiple
        selection, the others hidden). Fields are grouped as ``refresh.groups`` gives them, as
        Excel writes grouped fields (``tests/files/pivot_group``): a source field grouped by
        ranges itself, or fields grouping adds, without records, after the source's (named
        among the rows, columns and fields like the others; the source field they group
        their parent's).

        Args:
            source: The range with its header row, sheet-qualified (``"Data!A1:D9"``, whole columns
                ``"Data!A:D"``), or the name of a table or of a workbook-wide defined name that is
                one range (``"Sales"``): the cache then names it, so that the pivot table follows
                it as it grows (capture ``pivot_source``). Its fields are ``refresh.source``'s
                keys, in the range's column order; a table's totals row is not read.
            refresh: The table's computation (``xlrecalc.pivot.compute``'s, field for field),
                its items in Excel's build order. Its ``source`` has a record for every row of the
                source; of a range that ends below its data, one for each down to the last used
                cell of the range's own columns, a formatted empty one included, and a blank one
                more (capture ``pivot_open_ranges``). Its ``calculated_items`` are the cache's, in
                the solve order.
            row: The table's top row, 1-based (below its page fields).
            column: The table's left column, 1-based.
            rows: The row fields, outermost first.
            columns: The column fields, outermost first.
            pages: The page fields, top first.
            values: The data fields: each a field and its function, or a
                :class:`xlio.DataField` (its ``field`` the source's column, counted from 0,
                its ``name`` the data field's (``""``: the name Excel gives it, as a file
                without one reads), ``base_field`` -1 and ``base_item`` 1048832, as
                read where the file gives none, written as Excel builds them, 0).
            fields: Settings of the fields, by name, each as the reader gives them
                (:class:`xlio.PivotField`, its ``name`` the key). ``None``, and ``()`` for
                ``items`` and ``False`` for ``data_field``, mean "not given": the build derives
                ``axis``, ``data_field`` and ``items`` from ``rows``, ``columns``, ``pages``,
                ``values`` and ``refresh``, ``show_all`` as Excel builds a field (off),
                ``compact`` and ``outline`` from ``form``, and ``number_format`` from the
                source's. A value given is written as given.
            form: The table's form, and its fields' where not given: ``compact``, ``outline``
                (capture ``pivot_outline``) or ``tabular``.
            values_axis: The values field's axis, with two or more data fields.
            values_position: Its place among that axis's fields; ``None`` for last.
            row_grand_totals: The grand total row at the bottom (``rowGrandTotals``; Excel's
                UI calls it grand totals for columns).
            column_grand_totals: The grand total column at the right (``colGrandTotals``;
                Excel's UI: grand totals for rows).
            empty_text: A text shown in empty cells (``missingCaption``), or ``None``; Excel
                writes it into them as a cell typed with it (``-`` and a number as numbers;
                capture ``pivot_null_string``).
            show_empty: Empty cells shown as ``empty_text`` ("For empty cells show"); unchecked
                (``showMissing="0"``), they are written as 0 (capture
                ``pivot_layout_options``), ``empty_text`` kept as Excel keeps it.
            error_text: A text shown for error values (``showError``; ``""`` for none), or
                ``None`` to show the errors.
            merge_labels: Item labels merged and centered (``mergeItem``). With
                ``show_field_headers`` off and two values or more, the column labels' merges
                cover the captions below them, as in Excel (capture ``pivot_hidden_merges``).
            style: The table's style: its name, with the headers on and the stripes off as the
                dialog makes a table, or a :class:`xlio.PivotStyleInfo`, its boxes with it.
            calculated_fields: Each calculated field's formula by its name, with or without a
                leading ``=``, as ``xlrecalc.pivot.compute`` takes them: fields of the cache
                after the source's, on no axis, which ``values`` may name
                (``tests/files/pivot_calc``).
            filters: Its filters by label, value, date and Top 10, in order, each field by its
                index in the cache (the source's columns, then the fields grouping adds and the
                calculated ones), written as :meth:`Workbook.set_pivot_table` writes them;
                ``refresh`` is computed with them, ``refreshed`` the day relative dates count from.
            multiple_field_filters: "Allow multiple filters per field" (``multipleFieldFilters``).
            show_values_row: "Show the Values row" (capture ``pivot_values_row``); off, as the
                dialog makes a table.
            autofit_columns: "Autofit column widths on update". Off where a value is below the
                table, as Excel turns it.
            preserve_formatting: "Preserve cell formatting on update".
            show_field_headers: "Display field captions and filter drop downs"; off, the rows of
                headers are as Excel leaves them (capture ``pivot_table_options``); with
                ``merge_labels`` too, captions are covered.
            show_expand_buttons: "Show expand/collapse buttons".
            show_tooltips: "Show contextual tooltips".
            classic_layout: "Classic PivotTable layout".
            enable_show_details: "Enable show details".
            sort_field_list: The field list sorted A to Z, not in the source's order.
            custom_list_sort: "Use Custom Lists when sorting"; ``refresh`` has the order.
            pages_per_line: "Report filter fields per column", or per row with
                ``pages_over_then_down``; 0 for all of them in one.
            pages_over_then_down: The report filters run "Over, Then Down".
            compact_indent: "When in compact form indent row labels", in characters, 0 to 127.
            print_expand_buttons: "Print expand/collapse buttons".
            print_titles: "Set print titles": the table's labels become the sheet's print titles.
            repeat_labels_on_pages: "Repeat row labels on each printed page".
            alt_title: The alternative text's title.
            alt_text: The alternative text's description.
            auto_refresh: Excel refreshes the table as its source's cells change ("Auto Refresh"),
                a setting of the pivot cache as the three below. ``None``, for each of the four: a
                cache of its own has it as the dialog makes one (on for this one), and one shared
                keeps its own, where another value is refused
                (:meth:`Workbook.set_pivot_table` changes it for every table on the cache).
            refresh_on_load: "Refresh data when opening the file"; off in the dialog.
            save_data: "Save source data with file"; on in the dialog. Off, the file has no records.
            missing_items_limit: "Number of items to retain per field"; automatic in the dialog.
            share_cache_with: A pivot table over the same source, its sheet's name and its own,
                whose pivot cache the new one goes on, as Excel puts a second table over a source
                there (capture ``pivot_join``); one added before in this edit too. ``None``: a
                cache of its own. The cache gains the values of the fields it did not list and
                stays as it is otherwise. ``refresh.source`` is the cache's records, and its
                groups, calculated fields and calculated items the cache's own, or the call is
                refused. It is compared with the records alone, never with the source's cells: a
                table computed over the records joins a cache older than its source, and shows
                what the cache holds (:meth:`Workbook.stale_pivot_caches` says which are).
            name: The table's name; ``None`` for the first free ``PivotTableN``.

        Returns:
            The table's name.

        Raises:
            KeyError: No sheet of the source's name, or no table to share a cache with.
            ValueError: A ``refresh`` computed over other values than the records of the pivot
                cache to share, or one that contradicts it, or another ``auto_refresh`` than its
                own; a source that is none of these, or a name for
                something else than one range of the workbook, a setting that contradicts the build
                (an ``axis`` other than the field's place, ``data_field`` for a field not in
                ``values``, ``items`` other than ``refresh``'s), a table :meth:`refresh_pivot`
                refuses (the message names what), a ``refresh`` that does not agree with the
                source, fields and values given, a name this sheet's pivot tables hold, or a table
                over a cell holding a value or a formula, a table, another pivot table or merged
                cells.
        """
        if (self._pivot_room is None or self._styles is None or self._stored_cells is None
                or self._sheet_part is None):  # fmt: skip
            raise ValueError("a sheet not from a package")
        if self._package is None:
            raise ValueError("a sheet not from a package")
        from xlio import _pivot_change

        fromstring = xml.etree.ElementTree.fromstring
        written, origin, box = self._package._pivot_source(source)
        if row < 1 or column < 1:
            raise ValueError(f"a pivot table at row {row}, column {column}, off the sheet")
        names = list(refresh.source)
        formats = [refresh.number_formats.get(n, 0) for n in names]
        if any(n in names and g.base not in (None, names.index(n))
               for n, g in refresh.groups.items()):  # fmt: skip
            raise ValueError("a source field grouped on another")
        formulas = {n: f.removeprefix("=") for n, f in (calculated_fields or {}).items()}
        given_settings = (auto_refresh, refresh_on_load, save_data, missing_items_limit)
        cache_settings: dict[str, Any] = {
            k: v for k, v in zip(_CACHE_SETTINGS, given_settings, strict=True) if v is not None
        }
        joined = None if share_cache_with is None else self._package._joined(*share_cache_with)
        if joined is not None:
            for setting, value in cache_settings.items():
                held = getattr(joined.cache, setting)
                if value != held:
                    raise ValueError(f"{setting}={value} for a pivot cache whose own is {held}: it "
                                     "is the cache's, for every table on it")  # fmt: skip
            own = fromstring(new_cache_xml(written, names, formats, _new_uid()))
            _pivot_join.checked(joined.cache, read_cache(own, "", None).source, refresh, formulas)
            refresh = _pivot_join.aligned(joined.cache, refresh)
        else:
            self._check_records(refresh, origin, box)
        build, refresh = _resolve_build(
            names, box, refresh, formats, rows, columns, pages, values, fields, form,
            values_axis, values_position, formulas,
        )  # fmt: skip
        build = dataclasses.replace(
            build, row_grand_totals=row_grand_totals, column_grand_totals=column_grand_totals,
            empty_text=empty_text, show_empty=show_empty, error_text=error_text,
            merge=merge_labels,
            style=xlio.PivotStyleInfo(style, True, True, False, False, True)
            if isinstance(style, str) else style,
        )  # fmt: skip
        room = self._pivot_room(self.name)
        if name is None:
            n = 1
            while f"PivotTable{n}".casefold() in room.book_names:
                n += 1
            name = f"PivotTable{n}"
        elif not name or name.casefold() in room.sheet_names:
            raise ValueError(f"this sheet holds a pivot table named {name!r}")
        # the page fields above the table, it moved down to make room (capture pivot_pages)
        page_rows = places(len(build.pages), pages_per_line, pages_over_then_down)[1]
        top = max(row, page_rows + 2) if build.pages else row
        top_left = ref_of((top, column, top, column))
        if not build.rows and not build.columns and not build.data:  # the dialog's frame
            top_left = ref_of((top, column, top + 17, column + 2))  # (capture pivot_shapes)
        uid = _new_uid()
        cache_data = new_cache_xml(written, names, formats, uid, refresh.groups,
                                   formulas)  # fmt: skip
        if cache_settings:
            made = read_cache(fromstring(cache_data), "", None)
            changed = dataclasses.replace(made, **cache_settings)
            cache_data = _pivot_change.with_cache_settings(cache_data, made, changed)
        table_data = new_table_xml(name, top_left, build, _new_uid())
        if show_values_row:
            table_data = with_values_row(table_data, True)
        new_cache = read_cache(fromstring(cache_data), "", None)
        plain = read_pivot_table(fromstring(table_data), "", new_cache)
        table_data = _pivot_change.with_options(table_data, plain, dataclasses.replace(
            plain, autofit_columns=autofit_columns, preserve_formatting=preserve_formatting,
            show_field_headers=show_field_headers, show_expand_buttons=show_expand_buttons,
            show_tooltips=show_tooltips, classic_layout=classic_layout,
            enable_show_details=enable_show_details, sort_field_list=sort_field_list,
            custom_list_sort=custom_list_sort, pages_per_line=pages_per_line,
            pages_over_then_down=pages_over_then_down, compact_indent=compact_indent,
            print_expand_buttons=print_expand_buttons, print_titles=print_titles,
            repeat_labels_on_pages=repeat_labels_on_pages, alt_title=alt_title, alt_text=alt_text,
        ))  # fmt: skip
        root = fromstring(table_data)
        table = read_pivot_table(root, "", new_cache)
        if refresh.calculated_items:
            given = tuple(refresh.calculated_items)
            cache_data = _pivot_calc_write.cache_with_items(cache_data, given, len(table.fields))
            held = dataclasses.replace(table.cache, _calculated=given)
            table = dataclasses.replace(table, cache=held, calculated_items=given)
        refresh = normal_lines(table, refresh)
        _check_pivot(table, refresh)
        if filters:
            when = refresh.refreshed or _fresh.now()
            table_data = _pivot_filters.given(
                table_data, _pivot_filters.checked(filters, table, refresh), table, frozenset(),
                when.date(), room.date1904,
            )  # fmt: skip
        if multiple_field_filters:
            table_data = table_data.replace(b' multipleFieldFilters="0"', b"", 1)
        for lines, axis, shown, side in ((refresh.row_lines, build.rows, row_grand_totals, "row"),
                                         (refresh.column_lines, build.columns,
                                          column_grand_totals, "column")):  # fmt: skip
            grand = [k for k, (m, kind) in enumerate(pairs(lines)) if kind == "grand"]
            if any(i >= 0 for i in axis) and -2 not in axis and grand != (
                    [len(lines) - 1] if shown else []):  # fmt: skip
                raise ValueError(
                    f"the refresh's {side} lines need "
                    + ("one grand total, last" if shown else "no grand total")
                )
        across = max(len(refresh.column_lines), 1)
        for i, j, d in refresh.values:
            if not (0 <= i < len(refresh.row_lines) and 0 <= j < across
                    and 0 <= d < len(build.data)):  # fmt: skip
                raise ValueError(f"a value at {(i, j, d)!r} outside the table's lines")
        refresh, at, merges = _laid_out(table, refresh, _layout_options(root, table),
                                        room.date1904)  # fmt: skip
        first = min([at.top, *(r for r, _ in at.cells)])  # the page fields' rows included
        new = moved((first, at.left, at.bottom, at.right), 0, 0)  # on the grid
        wide = max([at.right, *(c for _, c in at.cells)])
        areas = [new] if wide == at.right else [  # its page fields side by side, past the table
            new, moved((first, at.left, first + at.pages - 1, wide), 0, 0)]  # fmt: skip
        taken = [b for b in (*room.boxes, *(a.box for a in self._pivot_adds),
                             *(t.box for t in self._tables), *(c.box for c in self._table_copies))
                 if any(_overlaps(b, area) for area in areas)]  # fmt: skip
        if taken:
            raise ValueError(f"a pivot table at {ref_of(new)} would cover {ref_of(taken[0])}")
        filled = [at for area in areas for at in self._holding(area)]
        if filled:
            raise ValueError(f"a pivot table at {ref_of(new)} over a value in "
                             f"{ref_of((*filled[0], *filled[0]))}")  # fmt: skip
        # Excel fits no columns holding a value from the table's top row down (capture
        # pivot_build: a value below the table turns fitting off, one above or to the right not)
        beside = self._holding((new[0], new[1], _MAX_ROWS, new[3]))
        if beside:
            table_data = re.sub(rb'\s+useAutoFormatting="1"', b"", table_data, count=1)
        styles = self._styles()._edit
        base = styles.records["cellXfs"][0] if styles.records["cellXfs"] else "<xf/>"
        drawn = table_borders(table, refresh, at) if draws_borders(table) else {}
        for r, c in sorted({**at.cells, **drawn}):
            value, role, level, number_format = at.cells.get((r, c)) or (None, "plain", 0, 0)
            xf = _pivot_xf(base, role, level, number_format)
            # an empty table's placeholder (capture pivot_shapes), or a table's without a style
            sides = frame_sides(level) if role == "frame" else drawn.get((r, c))
            xf = bordered(styles, xf, sides, self._edit_platform)
            if role == "frame" or (r, c) not in at.cells:
                self._cells[r, c] = Blank(styles._index("cellXfs", xf))
            else:
                self.set(r, c, value, style=styles._index("cellXfs", xf))
        self._steps += [MergeStep("mark", m) for m in merges]
        self._title(table, at)
        when = refresh.refreshed or _fresh.now()
        self._pivot_adds.append(_PivotAdd(
            name, new, cache_data, table_data, table, refresh, at, when,
            None if joined is None else joined.part, None if joined is None else joined.added,
        ))  # fmt: skip
        return name

    def _check_records(self, refresh: PivotRefresh, sheet: str | None, box: Box) -> None:
        """Refuse a refresh over other records than a new table's source has.

        Every row of a table (``sheet`` ``None``) or a range; of a range that ends below its data,
        those down to the last used cell of its columns and a blank one (capture
        ``pivot_open_ranges``).
        """
        height = box[2] - box[0]
        counts = {len(values) for values in refresh.source.values()}
        count = min(counts, default=height)
        if len(counts) > 1 or count > height or (count < height and sheet is None):
            raise ValueError(f"the refresh's source needs {height} records in each field")
        if count == height:
            return
        if not count or any(values[-1] is not None for values in refresh.source.values()):
            raise ValueError(f"the refresh's source has {count} records of a range of {height} "
                             "rows, and no blank one last, as Excel reads a range that ends below "
                             "its data")  # fmt: skip
        assert self._package is not None
        assert sheet is not None
        below = self._package.sheet(sheet)._holding((box[0] + count, box[1], box[2], box[3]))
        if below:
            raise ValueError(f"the refresh's source has {count - 1} records before its blank one, "
                             f"and {ref_of((*below[0], *below[0]))} holds a value")  # fmt: skip

    def remove_pivot_table(self, name: str) -> None:
        """Remove a pivot table, as Excel's Clear All over its whole range does.

        Its part goes, with the cells of its range and of the page fields above it: values,
        formats, merged labels, notes, links, validations and conditional formats. Its cache and
        records go too unless another pivot table, or a slicer or timeline, reads them. A slicer
        or timeline connected to it stays on its sheet, connected to the other tables it filters
        or to none, its choice kept (:meth:`remove_slicer` takes it away); what it does to the
        other tables' rows is as before (capture ``pivot_remove``, both platforms). A slicer or
        timeline removed later in the same edit (:meth:`remove_slicer`, :meth:`remove_timeline`)
        needs no refresh of this table and no longer keeps the cache: with the last of them, the
        cache goes too, its entry in the workbook part included. Remove the table first: a
        timeline, or a slicer whose field is on none of the table's axes, removed before it asks
        for the table's refresh, and without one it is refused.

        A chart that shows the table (a PivotChart) stays, as a plain chart: its link to the
        table (``pivotSource``) goes. Where its series' values hold caches, as in every file Excel
        saved, the series hold them as literals, as Excel writes them: the name as text, the
        category labels (two levels joined by a space), the values, a blank one as 0, without
        their number format. Excel for
        Mac numbers the series and categories instead of naming them in a chart on the table's
        own sheet, unless the workbook opened on another sheet that holds a chart of the table:
        the sheet a workbook opens on is no argument here, so xlio writes the named form on both
        platforms. A chart without caches keeps its references, the names emptied, the
        categories a multi-level reference, the caches still none: one of the two forms Excel
        writes for it, again by the sheet opened (capture ``pivot_chart_unlink``).

        Args:
            name: The pivot table's name, case aside.

        Raises:
            KeyError: The sheet has no pivot table of that name.
        """
        from xlio._clear import parse_box

        package = self._package
        if package is None or self._stored_cells is None:
            raise ValueError("a sheet not from a package")
        if name.casefold() in {r.table.name.casefold() for r in self._pivot_removes}:
            raise KeyError(f"no pivot table named {name!r} on sheet {self.name!r}")
        step = package._pivot_step(self.name, name, True)
        table = step.table
        reading = package._reading
        assert reading is not None
        box = parse_box(table.location.ref)
        if box is None:
            raise ValueError("the pivot table has no location")
        # its rules go with it, those this edit made too
        self._pivot_removes.append(step)
        for chart in package._shown_by(step.sheet, table.name):
            package._chart_changes.setdefault(chart, _ChartChanges()).unlink = True
        self._formats = [f for f in self._formats if f.table != step.part]
        self._early.pop(step.part, None)
        self._late.pop(step.part, None)
        # an earlier refresh of it in this edit, and the cells it wrote
        moved = [p for p in self._pivot_steps if p.part == step.part]
        self._pivot_steps = [p for p in self._pivot_steps if p.part != step.part]
        boxes: list[Box] = [box, *((at.top, at.left, at.bottom, at.right)
                        for p in moved if (at := p.layout) is not None)]  # fmt: skip
        place = table.location
        if place.rows_per_page:  # the page fields above it
            boxes.append((max(1, box[0] - 1 - place.rows_per_page), box[1], box[0] - 2,
                          box[1] + 3 * max(place.columns_per_page, 1) - 2))  # fmt: skip
        for b in boxes:
            stored = self._stored_cells(self.name, _range_ref(*b))
            edited = [(r, c) for r, c in self._cells if b[0] <= r <= b[2] and b[1] <= c <= b[3]]
            for at in {*stored, *edited}:
                self._cells[at] = Blank(0)
            for kind in get_args(ClearKind):
                self._clear(kind, *b)
        self._steps += [MergeStep("unmark", m) for m in step.merges]
        views: list[Any] = [*step.slicers, *step.timelines]
        for found in views:
            edits = [after for before, after in package._cache_edits if before.part == found.part]
            latest = edits[-1] if edits else found
            left = tuple(k for k in latest.tables
                         if (k[0].casefold(), k[1].casefold())
                         != (step.sheet.casefold(), table.name.casefold()))  # fmt: skip
            if left != latest.tables:
                package._cache_edits.append((latest, dataclasses.replace(latest, tables=left)))

    def copy_table(self, source_sheet: str, table: str, *, name: str, row: int, column: int) -> str:
        """Copy a stored table to this sheet, as Excel pastes a range holding the whole table.

        Written as Excel writes the table it pastes, alike on both platforms and by both routes
        (Ctrl+C and Ctrl+V, and ``Range.Copy``; captures ``copies`` and
        ``tests/captures/windows/copies.tsv``): a new part, its ``id`` one past the workbook's
        highest, new revision ids, ``ref`` and the ``autoFilter`` (and a ``sortState``) moved,
        the columns' ids, names and totals kept, a calculated column's formula and a totals
        row's naming the copy where they named the source, the style kept, and each
        differential format the table names copied into a new one. The cells are the caller's:
        Excel pastes the source's values and formulas, a formula naming the table renamed as in
        the calculated column. Excel names the copy after the source with a number (``Sales``
        to ``Sales3``, a second copy ``Sales4``); here the name is given.

        Args:
            source_sheet: The sheet holding the table, as stored.
            table: The table's name (``displayName``), case aside.
            name: The copy's name.
            row: The copy's top row, 1-based.
            column: The copy's left column, 1-based.

        Returns:
            The copy's name.

        Raises:
            KeyError: No such sheet, or no such table on it.
            ValueError: A copy off the grid, or a name Excel refuses or the workbook holds. At
                the save: a copy over a table or a merge.
        """
        if self._find_table is None or self._table_name is None:
            raise ValueError("a sheet not from a package")
        part, _, box = self._find_table(source_sheet, table)
        target = moved(box, row - box[0], column - box[1])
        chosen = self._table_name(name)
        self._table_copies.append(TableCopy(part, table, chosen, row, column, target))
        return chosen

    def copy_comments(
        self,
        source_sheet: str,
        area: str,
        *,
        rows: int,
        columns: int,
        column_width: Callable[[str, int], float],
        row_height: Callable[[str, int], float],
    ) -> None:
        """Copy the notes and threaded comments on a range's cells, as Excel pastes them.

        Each note or thread on a cell of ``area`` (on ``source_sheet``, as stored) goes to the
        cell ``rows`` and ``columns`` away on this sheet, as Excel copies them, alike on both
        platforms and by both routes (captures ``copies`` and
        ``tests/captures/windows/copies.tsv``): in cell order, a note with its author and text
        and a new revision id; a thread with new ids, its replies, person, time and text kept,
        and a new placeholder note. The note's box keeps the source's size and goes to the
        default place for its new cell, as Excel places it on the edit's platform (captures
        ``note_copy`` and ``copies``): the next column at 15 units, the row above at 10 units on
        Windows and 5 on the Mac, units pixels on Windows and points on the Mac; its anchor's far
        corner and its position in points measured with the sizes the caller gives. Excel for
        Mac gives a thread's placeholder its own size, 104 by 69 points. The cells' values are
        the caller's.

        Args:
            source_sheet: The sheet holding the notes, as stored.
            area: The cells copied (``"E1:E5"``).
            rows: How many rows down (negative: up) the copies go.
            columns: How many columns right (negative: left) the copies go.
            column_width: A column's width in points, by the sheet's name and the column's
                number (1-based), as the caller measures it on the edit's platform.
            row_height: A row's height in points, by the sheet's name and the row's number.

        Raises:
            KeyError: No such sheet.
            ValueError: An area that is not a range, or one moved off the grid. At the save: a
                copy onto a cell holding a note.
        """
        source, box = self._copy_source(source_sheet, area, rows, columns)
        self._comment_copies.append(CommentCopy(source, box, rows, columns, source_sheet,
                                                self.name, column_width, row_height))  # fmt: skip

    def copy_drawings(
        self,
        source_sheet: str,
        area: str,
        *,
        rows: int,
        columns: int,
        column_width: Callable[[str, int], float] | None = None,
        row_height: Callable[[str, int], float] | None = None,
    ) -> dict[str, str]:
        """Copy the pictures, shapes and charts over a range, as Excel pastes them.

        Each picture, shape, group or chart goes with a block that reaches to within one cell of
        each of its edges, unless it is fixed to the sheet (captures ``drawing_move`` and
        ``chart_copy_edges``, both platforms). It goes ``rows`` and ``columns`` away on this sheet,
        as Excel copies it, by both routes (captures ``copies`` and
        ``tests/captures/windows/copies.tsv``): after the drawing's objects (a drawing part made
        where the sheet has none), with the next ids, an Excel name (``Picture 3``) numbered as
        its id less one and another name kept, a new ``a16:creationId``, its anchor moved and its
        ``a:xfrm`` kept as stored; an image is shared, not stored again. On the same sheet a
        drawing anchored to two cells that moves as one (``editAs="oneCell"``) becomes a one-cell
        anchor of its size, as Excel pastes it; on another sheet it stays anchored to two cells.

        A chart's part is copied as stored, with its style and colors parts, but for new ids of
        its series (capture ``chart_copy``). Its references stay as they are, the cells they
        read copied or not; :meth:`Package.chart` with the copy's part changes them. A PivotChart's
        copy shows the same pivot table, which holds its formats apart from the original's
        (capture ``pivot_chart_moved``, both platforms).

        Args:
            source_sheet: The sheet holding the drawings, as stored.
            area: The cells copied (``"E7:I11"``).
            rows: How many rows down (negative: up) the copies go.
            columns: How many columns right (negative: left) the copies go.
            column_width: A column's width in points, by the sheet's name and the column's
                number (1-based), as the caller measures it on the edit's platform: needed for a
                drawing anchored to one cell, and for a chart copied on its own sheet that moves
                but does not size with its cells (``editAs="oneCell"``).
            row_height: A row's height in points, by the sheet's name and the row's number.

        Returns:
            Each chart part that went along, and its copy's part, in the drawing's order.

        Raises:
            KeyError: No such sheet.
            ValueError: An area that is not a range, or one moved off the grid; among the drawings
                that go, one whose size is needed and not given, a slicer or timeline, an object
                related to a part other than an image, or a chart in a group of shapes, showing a
                pivot table the workbook does not hold, or related to parts other than its style
                and colors.
        """
        source, box = self._copy_source(source_sheet, area, rows, columns)
        copy = DrawingCopy(source, box, rows, columns, source_sheet, column_width, row_height)
        return dict(self._paste(copy).charts)

    def move_drawings(
        self,
        source_sheet: str,
        area: str,
        *,
        rows: int,
        columns: int,
        column_width: Callable[[str, int], float] | None = None,
        row_height: Callable[[str, int], float] | None = None,
    ) -> dict[str, str]:
        """Move the drawings over a range of another sheet to this one, as Excel pastes a cut block.

        The pictures, shapes, groups and charts :meth:`copy_drawings` would copy, written as it
        writes them, and the originals gone, the charts with their parts and the source's drawing
        part once nothing is left in it; one that moves without sizing with its cells becomes a
        one-cell anchor here too (captures ``drawing_move`` and ``chart_copy_edges``, both
        platforms). A chart's references stay as they are: :meth:`Package.chart` with the part
        returned changes those that follow the cells. The arguments are :meth:`copy_drawings`'.

        Returns:
            Each chart part moved, and its new part, in the drawing's order.

        Raises:
            KeyError: No such sheet.
            ValueError: As :meth:`copy_drawings`; this sheet itself as the source.
        """
        source, box = self._copy_source(source_sheet, area, rows, columns)
        if source == self.part:
            raise ValueError("drawings moved within their sheet keep their parts: move their "
                             "anchors")  # fmt: skip
        copy = self._paste(DrawingCopy(source, box, rows, columns, source_sheet, column_width,
                                       row_height, cut=True))  # fmt: skip
        package = self._package
        assert package is not None
        if copy.anchors:
            package.sheet(source_sheet)._drawing_cuts.append(copy)
        for part in copy.charts:
            package._chart_changes.pop(part, None)
            package._chart_copies.pop(part, None)
        return dict(copy.charts)

    def _paste(self, copy: DrawingCopy) -> DrawingCopy:
        """``copy`` with its drawings, its charts' parts copied, waiting to be written here."""
        package = self._package
        if package is None:
            raise ValueError("a sheet not from a package")
        copy = drawings_going(package._edit, copy, self.part)
        found = [(part, package._pivot_chart(part)) for part in chart_parts(copy)]
        charts = {}
        for part, shown in found:
            made = charts[part] = copy_chart(package._edit, part)
            if shown is not None:
                package._copy_pivot_chart(part, made, *shown, cut=copy.cut)
        copy = dataclasses.replace(copy, charts=charts)
        if copy.anchors:
            self._drawing_copies.append(copy)
        return copy

    def _copy_source(
        self, sheet: str, area: str, rows: int, columns: int
    ) -> tuple[str, tuple[int, int, int, int]]:
        from xlio._clear import parse_box

        if self._sheet_part is None:
            raise ValueError("a sheet not from a package")
        part = self._sheet_part(sheet)
        box = parse_box(area)
        if box is None:
            raise ValueError(f"not a range: {area!r}")
        moved(box, rows, columns)
        return part, box

    def set_tab_color(self, color: ColorSpec | None) -> None:
        """Color the sheet's tab, or remove its color with ``None``.

        ``color`` is ``"RRGGBB"`` or an :class:`xlio.Color` (a theme color with its tint, say),
        written as Excel writes a tab color (captures ``book_apply`` and ``book_ops``, both
        platforms): ``<tabColor>`` first in ``<sheetPr>``, which goes when it holds nothing
        else.

        Raises:
            ValueError: ``color`` is not a color.
        """
        if self._book is None:
            raise ValueError("a sheet not from a package")
        self._book().apply(TabColor(self.name, color))

    def set_sheet_format(self, change: SheetFormat) -> None:
        """Change the sheet's defaults: column width, base width, row height.

        Written as Excel writes Format > Default Width (capture ``sheet_format``); a later
        change replaces an earlier one.
        """
        self._format = change

    def _layout(self) -> SheetChange | None:
        if not (self._columns or self._rows or self._steps or self._format):
            return None
        return SheetChange(columns=dict(self._columns), rows=dict(self._rows),
                           steps=list(self._steps),
                           sheet_format=self._format)  # fmt: skip

    @property
    def changed(self) -> bool:
        """Whether anything is waiting to be written."""
        return bool(self._cells or self._cached or self._marks or self._fills or self._clears
                    or self._parts_changed or self._layout() is not None
                    or bool(self._calculated))  # fmt: skip

    @property
    def _parts_changed(self) -> bool:
        return bool(self._clears or self._links or self._tables or self._validations
                    or self._formats or self._notes or self._pictures or self._views
                    or self._sparklines or self._panes is not None
                    or self._selection is not None
                    or self._replies or self._protection is not None
                    or self._page is not None or self._autofilter is not None
                    or self._sort_state is not None or self._outline_props is not None
                    or self._table_copies or self._comment_copies
                    or self._drawing_copies or self._drawing_cuts
                    or self._chart_removes or self._pivot_steps
                    or self._pivot_adds or self._pivot_removes or self._table_sorts)  # fmt: skip


class _PivotStep(NamedTuple):
    table: xlio.PivotTable
    part: str
    cache: str
    records: str | None
    date1904: bool
    refresh: PivotRefresh | None = None
    layout: Any = None
    when: datetime.datetime | None = None
    sharing: tuple[tuple[str, str], ...] = ()
    """The other tables on its cache, by sheet and name."""
    cache_refresh: PivotRefresh | None = None
    """What the cache is written from where its tables share it; ``None``: the table's refresh."""
    writes_cache: bool = True
    """This step writes the cache and records (one step per shared cache does)."""
    formats: tuple[Any, ...] = ()
    """The table's own formats (``_pivot_formats.PivotFormat``)."""
    conditions: tuple[_pivot_conditions.Condition, ...] = ()
    """The conditional formats of its fields."""
    carried: _pivot_conditions.Carried | None = None
    """Moved: the cells it left, and how far."""
    ruled: Mapping[int, Sequence[Box] | None] = {}
    """Where each of their rules applies once laid out, by priority; ``None`` one that goes."""
    drops_missing: bool = False
    """The cache drops missing items (``missingItemsLimit="0"``)."""
    options: Any = None
    """The table's layout options (``_Options``)."""
    merges: tuple[str, ...] = ()
    """The sheet's merged ranges inside the table's location before the refresh."""
    table_data: bytes = b""
    """The table definition as stored."""
    cache_data: bytes = b""
    """The cache definition as stored."""
    rebuilt: bool = False
    """``table_data`` and ``cache_data`` are rebuilt to a changed source's fields."""
    rebuilt_table: bool = False
    """``table_data`` alone is changed, by an edit."""
    sheet: str = ""
    """The sheet's name."""
    workbook: str = ""
    """The workbook's part."""
    slicers: tuple[xlio.SlicerCache, ...] = ()
    """The slicer caches of its pivot cache, whichever tables they filter."""
    timelines: tuple[xlio.TimelineCache, ...] = ()
    """The timeline caches, likewise."""
    driven: frozenset[str] = frozenset()
    regroups: bool = False
    """The edit groups or ungroups a field of the cache."""
    """The table's fields its slicers and timelines filter."""
    after: _slicer_write.Driven | None = None
    """The slicer and timeline caches after the refresh, on the step that writes the cache."""
    stored: tuple[tuple[xlio.SlicerCache, ...], tuple[xlio.TimelineCache, ...]] | None = None
    """``slicers`` and ``timelines`` as the file holds them, where an edit changes them."""
    views: tuple[xlio.SlicerCache | xlio.TimelineCache, ...] = ()
    """Every slicer and timeline cache of its pivot cache, as stored."""
    renamed: str | None = None
    """Its name after the edit."""
    to: tuple[str, int, int] | None = None
    """Moved: the sheet, row and column of its new top left."""
    moved: tuple[str, str, str] | None = None
    """Moved to another sheet: its sheet's part, the other's, and the other's name."""
    own_cache: bool = False
    """The refresh makes it a pivot cache of its own (a source changed beside what stays on it)."""
    sheet_ids: Mapping[str, int] = {}
    """Each sheet's ``sheetId`` by its name, casefolded."""
    marks_left: frozenset[str] = frozenset()
    """The slicer caches whose items an edit does not mark anew."""
    edits: bool = False
    """An edit of the table over the cache's own records, not a refresh: no refresh stamps."""
    listed: frozenset[str] = frozenset()
    """The fields on no axis whose values the cache goes on listing (a grouping by hand gone)."""
    renewed: frozenset[str] = frozenset()
    """The fields whose items an edit makes anew: their numbers grouped no more."""
    kept: frozenset[str] = frozenset()
    """The fields on no axis of the tables refreshed whose items a refresh keeps."""
    gone: tuple[xlio.SlicerCache | xlio.TimelineCache, ...] = ()
    """The slicer and timeline caches of fields the source lost, which the refresh removes."""
    down: int = 0
    """How many rows an edit's new page fields push the table down."""
    drops_formats: bool = False
    """The table's own formats go, not preserved on a refresh."""


def _source_changed(step: _PivotStep, refresh: PivotRefresh) -> _PivotStep:
    """The step with its fields rebuilt where the refresh's source names other fields.

    As Excel's refresh rebuilds them (capture ``pivot_source_change``; ``_pivot_source``), and
    without the groupings its values no longer fit (capture ``pivot_group_changes``).

    Raises:
        ValueError: A rebuild not captured.
    """
    from xlio._pivot_formats import read_formats
    from xlio._pivot_source import broken_groupings, field_map, rebuilt_cache, with_added

    cache = step.table.cache
    names = [f.name for f in cache.fields if f.database_field]
    new = list(refresh.source)
    fields = field_map(names, new)
    values = {k: refresh.source[n] for k, n in zip(fields, new, strict=True) if k is not None}
    broken = frozenset() if step.edits else broken_groupings(cache, values)
    if new == names and not broken:
        return step
    mapping = with_added(cache, fields, broken)
    fromstring = xml.etree.ElementTree.fromstring
    cache_data = rebuilt_cache(step.cache_data, new, mapping, broken)
    # a new field without blanks takes its column's format (capture pivot_source_driven)
    formats_of = [refresh.number_formats.get(n, 0) if None not in refresh.source[n] else 0
                  for n in new]  # fmt: skip
    grouping = {k for k, f in enumerate(cache.fields)
                if f.group is not None and not f.database_field and k not in mapping}  # fmt: skip
    table_data = rebuilt_table(step.table_data, mapping, formats=formats_of,
                               ungrouped=new == names)  # fmt: skip
    rebuilt = read_cache(fromstring(cache_data), step.cache, cache.id)
    rebuilt = dataclasses.replace(rebuilt, _records=cache._records)
    if step.table.filters:
        named = read_pivot_table(fromstring(table_data), step.part, rebuilt)
        table_data = _pivot_filters.measured(table_data, named)
    root = fromstring(table_data)
    table = read_pivot_table(root, step.part, rebuilt)
    stay = [p for p in step.table.page_fields if p.field not in grouping or not broken]
    if len(table.page_fields) != len(stay):
        raise ValueError("a page field leaving a pivot table (not captured)")
    formats = read_formats(root) if step.formats else ()
    # a slicer or a timeline of a field that left goes with it (capture pivot_source_driven)
    left = {f.name for f in rebuilt.fields}
    slicers = tuple(c for c in step.slicers if c.source_name in left)
    timelines = tuple(c for c in step.timelines if c.source_name in left)
    views: tuple[Any, ...] = (*step.slicers, *step.timelines)
    gone = tuple(c for c in views if c.source_name not in left)
    driven = _slicer_write.driven_fields(step.sheet, table, (*slicers, *timelines))
    timed = [t for t in step.timelines if _slicer_write.filters_table(t, step.sheet, step.table)]
    if timed and not any(t in timelines for t in timed):  # it needs no later Excel any more
        table_data = _pivot_filters.versioned(table_data, True, False)
    # the values of one grouped by hand stay listed, on an axis or not
    listed = frozenset(cache.fields[k].name for k in broken
                       if any(f.group is not None and f.group.base == k and f.group.discrete
                              for f in cache.fields))  # fmt: skip
    return step._replace(table=table, table_data=table_data, cache_data=cache_data, rebuilt=True,
                         listed=listed,
                         formats=formats, conditions=_pivot_conditions.read_conditions(root),
                         options=_layout_options(root, table), slicers=slicers,
                         timelines=timelines, driven=driven, gone=gone)  # fmt: skip


def _repointed(step: _PivotStep, refresh: PivotRefresh) -> tuple[_PivotStep, PivotRefresh]:
    """What points at an item by its position, at the place the refresh leaves the item.

    A page showing an item dropped shows all, and a value shown relative to one is shown normally
    (capture ``pivot_items_gone``); ``page_items`` of the refresh given back are positions after it.
    """
    from xlio._pivot_source import repointed

    table = step.table
    _check_pages(table, refresh)

    def moved(k: int, position: int) -> int | None:
        before = [i for i in table.fields[k].items if i.type == "data"]
        after = [i for i in refresh.items.get(table.fields[k].name, ()) if i.type == "data"]
        if not 0 <= position < len(before):
            return position
        held = identity(before[position].value)
        found = next((j for j, i in enumerate(after) if identity(i.value) == held), None)
        if found is None and table.cache.fields[k].group is not None:
            return position  # a group whose text the new bounds change
        return found

    pages = dict(refresh.page_items)
    for p in table.page_fields:
        name = table.fields[p.field].name
        position = pages.get(name, p.item)
        if position is not None and name in refresh.items:
            pages[name] = moved(p.field, position)
    if pages != refresh.page_items:
        refresh = dataclasses.replace(refresh, page_items=pages)
    counts = {k: sum(i.type == "data" for i in refresh.items[f.name])
              for k, f in enumerate(table.fields) if f.name in refresh.items}  # fmt: skip
    data = repointed(step.table_data, moved, counts)
    return (_with_table(step, data) if data != step.table_data else step), refresh


def _shown_items(
    table: xlio.PivotTable, refresh: PivotRefresh, field: xlio.CacheField
) -> tuple[xlio.SlicerItem, ...]:
    """A new slicer's items, those its table shows of the field chosen."""
    page = next((p for p in table.page_fields if table.fields[p.field].name == field.name), None)
    item = refresh.page_items.get(field.name, page.item) if page is not None else None
    data = [i for i in refresh.items.get(field.name, ()) if i.type == "data"]
    if item is not None and 0 <= item < len(data):
        shown = {identity(data[item].value)}
    else:
        shown = {identity(i.value) for i in data if not i.hidden}
    return tuple(xlio.SlicerItem(k, identity(v) in shown) for k, v in enumerate(field_items(field)))


def _unpaged(
    refreshes: Mapping[tuple[str, str], PivotRefresh], cache: xlio.SlicerCache, package: Package
) -> dict[tuple[str, str], PivotRefresh]:
    """The refreshes showing the slicer's items in its page field, not one chosen there."""
    out = {}
    for key, refresh in refreshes.items():
        table = package._pivot_step(*key, True).table
        paged = any(table.fields[p.field].name == cache.source_name and p.item is not None
                    for p in table.page_fields)  # fmt: skip
        mine = any((s.casefold(), t.casefold()) == (key[0].casefold(), key[1].casefold())
                   for s, t in cache.tables)  # fmt: skip
        if paged and mine:
            pages = {**refresh.page_items, cache.source_name: None}
            refresh = dataclasses.replace(refresh, page_items=pages)
        out[key] = refresh
    return out


def _with_cache(
    step: _PivotStep, data: bytes, calculated: Sequence[xlio.CalculatedItem]
) -> _PivotStep:
    """The step over its cache's definition changed to ``data``, with these calculated items."""
    cache = step.table.cache
    new = read_cache(xml.etree.ElementTree.fromstring(data), step.cache, cache.id)
    new = dataclasses.replace(new, _records=cache._records, _calculated=tuple(calculated))
    table = dataclasses.replace(step.table, cache=new, calculated_items=tuple(calculated))
    return step._replace(table=table, cache_data=data, rebuilt=True)


def _with_table(step: _PivotStep, data: bytes) -> _PivotStep:
    """The step with its table's definition changed to ``data``, its options and formats read."""
    from xlio._pivot_formats import read_formats

    root = xml.etree.ElementTree.fromstring(data)
    table = read_pivot_table(root, step.part, step.table.cache)
    formats = read_formats(root) if step.formats else ()
    return step._replace(table=table, table_data=data, rebuilt_table=True, formats=formats,
                         conditions=_pivot_conditions.read_conditions(root),
                         options=_layout_options(root, table))  # fmt: skip


class _PivotAdd(NamedTuple):
    name: str
    box: Box
    cache: bytes
    table_data: bytes
    table: xlio.PivotTable
    refresh: PivotRefresh
    layout: Any
    when: datetime.datetime
    joins: str | None = None
    """The pivot cache's part it joins, stored."""
    joins_added: _PivotAdd | None = None
    """The table added before on whose cache it goes."""


def _added_table(a: _PivotAdd) -> xlio.PivotTable:
    """A new pivot table as its part holds it."""
    data = table_xml(a.table_data, a.table, a.refresh, a.layout)
    return read_pivot_table(xml.etree.ElementTree.fromstring(data), "", a.table.cache)


class _Joined(NamedTuple):
    """The pivot cache a new table joins."""

    cache: xlio.PivotCache
    part: str | None
    added: _PivotAdd | None


class _PivotRoom(NamedTuple):
    """What a new pivot table on a sheet must keep clear of."""

    book_names: set[str]
    """The workbook's pivot tables' names, casefolded."""
    sheet_names: set[str]
    """The sheet's."""
    boxes: list[Box]
    """The sheet's tables, pivot tables and merged cells."""
    date1904: bool


_MAX_ROWS = 1_048_576


def _new_uid() -> str:
    return _fresh.guid()


def _overlaps(a: Box, b: Box) -> bool:
    return a[0] <= b[2] and b[0] <= a[2] and a[1] <= b[3] and b[1] <= a[3]


def _resolve_build(
    names: list[str],
    box: Box,
    refresh: PivotRefresh,
    formats: list[int],
    rows: Sequence[str],
    columns: Sequence[str],
    pages: Sequence[str],
    values: Sequence[tuple[str, BuildFunction] | xlio.DataField],
    fields: Mapping[str, xlio.PivotField],
    form: str,
    values_axis: str,
    values_position: int | None,
    formulas: Mapping[str, str],
) -> tuple[TableBuild, PivotRefresh]:
    """A new table's settings, each one resolved, and its refresh as the build writes it.

    Raises:
        ValueError: A source, fields or values that do not agree with ``refresh``, or a
            setting given that contradicts the build.
    """
    if len(names) != box[3] - box[1] + 1:
        raise ValueError(f"the refresh's source has {len(names)} fields for "
                         f"{box[3] - box[1] + 1} columns")  # fmt: skip
    if len({n.casefold() for n in names}) != len(names) or not all(names):
        raise ValueError("the source's fields need names, each its own")
    if form not in ("compact", "outline", "tabular"):
        raise ValueError(f"a pivot table in {form!r} form")
    sources = len(names)
    names = [*names, *(n for n in refresh.groups if n not in names)]  # grouping adds these
    taken = {n.casefold() for n in names}
    for n in formulas:  # then the calculated fields
        if not n or n.casefold() in taken:
            raise ValueError(f"a calculated field named {n!r}, a name the cache holds")
        taken.add(n.casefold())
    names = [*names, *formulas]
    formats = [*formats, *[0] * (len(names) - sources)]
    index = {n: k for k, n in enumerate(names)}
    for n in (*rows, *columns, *pages, *fields):
        if n not in index:
            raise ValueError(f"no field {n!r} in the source")
    placed = [*rows, *columns, *pages]
    if len(set(placed)) != len(placed):
        raise ValueError("a field placed twice among the rows, columns and pages")
    plain = [v for v in values if isinstance(v, tuple)]
    if len(set(plain)) != len(plain):
        raise ValueError("a data field given twice")
    functions = get_args(BuildFunction)
    asked: list[tuple[str, BuildFunction]] = []
    for v in values:
        if isinstance(v, tuple):
            field_name, function = v
            if field_name not in index:
                raise ValueError(f"no field {field_name!r} in the source")
        else:
            if not 0 <= v.field < len(names):
                raise ValueError(f"a data field of field {v.field}, which the cache lacks")
            field_name, function = names[v.field], v.function
        if function not in functions:
            raise ValueError(f"a data field summarized by {function}")
        asked.append((field_name, function))
    # a calculated field's data field is named as one of numbers (tests/files/pivot_calc)
    named = data_field_names(asked, {**refresh.source, **dict.fromkeys(formulas, ())})
    data = []
    for v, (field_name, function), auto in zip(values, asked, named, strict=True):
        k = index[field_name]
        if isinstance(v, tuple):
            data.append(xlio.DataField(auto, k, function, number_format=formats[k] or None))
        else:
            data.append(dataclasses.replace(v, name=v.name or auto, number_format=(
                formats[k] or None) if v.number_format is None else v.number_format))  # fmt: skip
    taken = {f.casefold() for f in names[:sources]}
    clash = [d.name for d in data if d.name.casefold() in taken]
    if clash:
        raise ValueError(f"a data field named as a field: {clash[0]!r}")
    if len({d.name.casefold() for d in data}) != len(data):
        raise ValueError("two data fields of one name")
    row_fields = [index[n] for n in rows]
    column_fields = [index[n] for n in columns]
    on_rows = values_axis == "rows"
    position = None
    if values_axis not in ("columns", "rows"):
        raise ValueError(f"the values field on the {values_axis!r}")
    if len(data) < 2:
        if on_rows or values_position is not None:
            raise ValueError("the values field placed beside one data field (it shows with "
                             "two or more)")  # fmt: skip
    else:
        target = row_fields if on_rows else column_fields
        at = len(target) if values_position is None else values_position
        if not 0 <= at <= len(target):
            raise ValueError(f"the values field at {at}, beside {len(target)} fields")
        target.insert(at, -2)
        position = at if at < len(target) - 1 else None
    for n in (*rows, *columns, *pages):
        if n in formulas:
            raise ValueError(f"calculated field {n!r} on an axis (Excel puts it in the values)")
        items = refresh.items.get(n)
        group = refresh.groups.get(n)  # a grouped field's items index its groups
        shared = group.items if group is not None else refresh.shared_items.get(n)
        if items is None or shared is None:
            raise ValueError(f"the refresh gives no items for field {n!r}")
        for item in items:
            if item.type != "data" or item.index is None or not 0 <= item.index < len(shared):
                raise ValueError(f"an item of field {n!r} that is not one of its shared items")
    axes = {**dict.fromkeys(rows, "axisRow"), **dict.fromkeys(columns, "axisCol"),
            **dict.fromkeys(pages, "axisPage")}  # fmt: skip
    summarized = {d.field for d in data}
    tabular = form == "tabular"
    compact = form == "compact"
    resolved = []
    for k, n in enumerate(names):
        given = fields.get(n)
        f = given if given is not None else xlio.PivotField(n)
        if f.name != n:
            raise ValueError(f"the settings of field {n!r} name {f.name!r}")
        axis = cast(Literal["axisRow", "axisCol", "axisPage"] | None, axes.get(n))
        if f.axis is not None and f.axis != axis:
            raise ValueError(f"field {n!r} given on {f.axis}, placed on {axis or 'no axis'}")
        if f.data_field and k not in summarized:
            raise ValueError(f"field {n!r} given as a data field, not in the values")
        # a page field's chosen item is written without hidden ones: its order alone
        page = axis == "axisPage"
        mine = [(i.index, page or i.hidden) for i in f.items if i.type == "data"]
        if mine and mine != [(i.index, page or i.hidden) for i in refresh.items.get(n, ())]:
            raise ValueError(f"field {n!r} given items other than the refresh's")
        if "default" in f.subtotals and len(f.subtotals) > 1:
            raise ValueError(f"field {n!r} with automatic subtotals beside functions")
        if f.sort_by is not None and (f.sort_type == "manual" or axis not in
                                      ("axisRow", "axisCol")):  # fmt: skip
            raise ValueError(f"field {n!r} sorted by values without an order or off the rows "
                             "and columns")  # fmt: skip
        if f.sort_by is not None and not 0 <= f.sort_by.data_field < len(data):
            raise ValueError(f"field {n!r} sorted by a data field the table lacks")
        resolved.append(dataclasses.replace(
            f, axis=axis, data_field=k in summarized, items=(),
            compact=compact if f.compact is None else f.compact,
            outline=(not tabular) if f.outline is None else f.outline,
            show_all=False if f.show_all is None else f.show_all,
            number_format=(formats[k] or None) if f.number_format is None else f.number_format,
        ))  # fmt: skip
    chosen: list[tuple[int, int | None]] = []
    multiple: set[int] = set()
    page_items = dict(refresh.items)
    for n in pages:
        k = index[n]
        shown = [j for j, i in enumerate(page_items[n]) if not i.hidden]
        picked = refresh.page_items.get(n)
        if picked is not None:
            if picked not in shown:
                raise ValueError(f"page field {n!r} showing item {picked}, which is hidden or not "
                                 "one of its own")  # fmt: skip
            shown = [picked]
        if not shown:
            raise ValueError(f"page field {n!r} with no item shown")
        flag = resolved[k].multiple_items
        if flag is None:  # several items chosen, one hidden at least
            flag = 1 < len(shown) < len(page_items[n])
        if flag:  # the items shown as given (capture pivot_shapes, multi_*)
            chosen.append((k, None))
            multiple.add(k)
        elif len(shown) == len(page_items[n]):
            chosen.append((k, None))
        elif len(shown) == 1:  # one item chosen: Excel hides none (capture pivot_filters)
            chosen.append((k, shown[0]))
            page_items[n] = [dataclasses.replace(i, hidden=False) for i in page_items[n]]
        else:  # items hidden without the flag, as given (capture pivot_shapes, multi_unflagged)
            chosen.append((k, None))
    itemized = frozenset(index[n] for n in refresh.items if n in index)
    build = TableBuild(resolved, row_fields, column_fields, chosen, data, itemized,
                       frozenset(multiple), data_on_rows=on_rows and len(data) > 1,
                       data_position=position, form=form,
                       calculated=frozenset(index[n] for n in formulas))  # fmt: skip
    return build, dataclasses.replace(refresh, items=page_items, page_items={})


def _merged(refreshes: list[PivotRefresh]) -> PivotRefresh:
    """The refresh a shared cache is written from: the tables' refreshes taken together."""
    first = refreshes[0]
    shared: dict[str, Sequence[CacheValue]] = {}
    formats: dict[str, int] = {}
    for r in refreshes:
        if dict(r.source) != dict(first.source) or r.refreshed_by != first.refreshed_by:
            raise ValueError("refreshes of one cache with different sources or authors")
        if list(r.calculated_items) != list(first.calculated_items):
            raise ValueError("refreshes of one cache with different calculated items")
        for name, items in r.shared_items.items():
            if shared.setdefault(name, items) != items:
                raise ValueError(f"refreshes of one cache with different items for {name!r}")
        for name, number_format in r.number_formats.items():
            if formats.setdefault(name, number_format) != number_format:
                raise ValueError(f"refreshes of one cache with different formats for {name!r}")
    return dataclasses.replace(first, shared_items=shared, number_formats=formats)


class _Options(NamedTuple):
    """A table's layout options that a refresh models (capture ``pivot_layout_options``)."""

    empty: Any = None
    """What empty value cells hold, or ``None``: their text (``missingCaption``) as typed into a
    cell, 0 where none is shown (``showMissing="0"``); captures ``pivot_layout_options``,
    ``pivot_null_string``."""
    error_text: str | None = None
    """Error values written as this text (``showError``, ``errorCaption``; "" for none)."""
    repeat: frozenset[str] = frozenset()
    """The fields whose item labels are repeated on each line (``fillDownLabels``)."""
    merge: bool = False
    """Item labels merged over their lines and centered (``mergeItem``)."""
    indent: int = 1
    """The compact form's indent per level, in characters."""
    blank: tuple[int, ...] = ()
    """The row fields' levels with a blank line after each of their groups (``insertBlankRow``)."""


def _layout_options(root: Any, table: xlio.PivotTable) -> _Options:
    """The layout options of a pivot table's definition that change its cells.

    Raises:
        ValueError: An option not modeled yet: merged item labels, blank lines after the items of
            a row field not the innermost, a table AutoFormat.
    """
    if any(
        root.get(f"apply{kind}Formats") in ("1", "true") for kind in ("Border", "Font", "Pattern")
    ):  # a table AutoFormat of Excel 2003's, drawn again by its number, beside a style too
        # (captures pivot_no_style, auto_*; pivot_old_formats)
        raise ValueError("a pivot table with a table AutoFormat "
                         f"(autoFormatId {root.get('autoFormatId')})")  # fmt: skip
    a = root.attrib
    merge = a.get("mergeItem") == "1"
    ns = root.tag[: root.tag.index("}") + 1] if root.tag.startswith("{") else ""
    rows = [i for i in table.row_fields if i >= 0]
    repeat = set()
    blank: list[int] = []
    for k, e in enumerate(root.iter(f"{ns}pivotField")):
        if e.get("insertBlankRow") == "1" and k in rows[:-1]:  # the innermost's: no line
            blank.append(rows.index(k))
        if any(x.get("fillDownLabels") == "1" for x in e.iter() if x is not e):
            repeat.add(table.fields[k].name)
    error = (a.get("errorCaption") or "") if a.get("showError") == "1" else None
    empty: Any = None
    if a.get("showMissing") == "0":
        empty = 0
    elif a.get("missingCaption"):
        empty = _as_typed(a["missingCaption"])
    return _Options(empty, error, frozenset(repeat), merge, table.compact_indent,
                    tuple(sorted(blank)))  # fmt: skip


def _as_typed(text: str) -> Any:
    """A pivot table's text for empty cells as Excel writes it in them: as a cell typed with it.

    A number is written as one, ``-`` as 0, other text as text (capture ``pivot_null_string``).

    Raises:
        ValueError: A text Excel may read as a number, a date or a time otherwise (not captured).
    """
    if text.strip() == "-":
        return 0
    try:
        number = float(text)
    except ValueError:
        number = None
    if number is not None and re.fullmatch(r"\s*[+-]?(\d+\.?\d*|\.\d+)([eE][+-]?\d+)?\s*", text):
        return number
    if re.search(r"\d", text):
        raise ValueError(f"a pivot table's text for empty cells {text!r} Excel may read as a "
                         "number (not captured)")  # fmt: skip
    return text


def _caches_of(
    reading: xlio.Workbook, cache: xlio.PivotCache
) -> tuple[tuple[xlio.SlicerCache, ...], tuple[xlio.TimelineCache, ...]]:
    """The slicer and timeline caches that read a pivot cache."""
    number = cache.pivot_cache_id
    if number is None:
        return (), ()
    return (
        tuple(s for s in reading.slicer_caches if s.pivot_cache_id == number and not s.olap),
        tuple(t for t in reading.timeline_caches if t.pivot_cache_id == number),
    )


def _sheet_ids(reading: xlio.Workbook) -> dict[str, int]:
    return {name.casefold(): number for number, name in reading._sheet_names().items()}


def _slicers_applied(
    group: list[tuple[_PivotStep, PivotRefresh]],
    platform: str,
    beside: frozenset[tuple[str, str]] = frozenset(),
) -> list[tuple[_PivotStep, PivotRefresh]]:
    """The refreshes of every table on a cache as its slicers and timelines have them.

    The first step carries the slicer and timeline caches to write. ``beside``: the cache's tables
    left out, which an edit leaves alone.

    Raises:
        ValueError: A refresh that shows an item against a slicer or a page item its field
            lacks, or a shape not captured.
    """
    group = [_repointed(_source_changed(step, refresh), refresh) for step, refresh in group]
    first = group[0][0]
    if not first.slicers and not first.timelines:
        return group
    members = [_slicer_write.Member(s.sheet, s.table, normal_lines(s.table, r)) for s, r in group]
    after = _slicer_write.driven(members, first.slicers, first.timelines, platform,
                                 beside, refreshes=not first.edits,
                                 marks_left=first.marks_left)  # fmt: skip
    out = []
    for k, ((step, _), member) in enumerate(zip(group, after.members, strict=True)):
        carried = step._replace(after=after) if k == 0 else step
        out.append((carried, member.refresh))
    return out


def _laid_out(
    table: xlio.PivotTable, refresh: PivotRefresh, options: _Options, date1904: bool
) -> tuple[PivotRefresh, Any, list[str]]:
    """A table's cells after ``refresh``, its layout options applied, and its merged labels.

    The refresh with the blank lines Excel lays out added (``insertBlankRow``), the layout, and
    the merged labels' ranges (``mergeItem``; capture ``pivot_layout_options``).
    """
    if options.blank and -2 not in table.row_fields:  # there value_rows adds them
        # laid out by Excel, not computed (pivot_layout_options)
        refresh = blank_lines(refresh, options.blank)
    once, across = table, {i for i in table.column_fields if i >= 0}
    if options.merge and any(table.fields[i].repeat_labels for i in across):
        once = dataclasses.replace(table, fields=tuple(  # merged as without their labels repeated
            dataclasses.replace(f, repeat_labels=False) if i in across else f
            for i, f in enumerate(table.fields)))  # (capture pivot_repeat_columns) # fmt: skip
    at = layout(once, refresh, date1904, options.repeat)
    if options.indent != 1:  # captures pivot_classic, pivot_hidden_merges
        for at_cell, (value, role, level, number_format) in list(at.cells.items()):
            if role == "row" and level:
                at.cells[at_cell] = (value, role, level * options.indent, number_format)
    bare = set() if options.empty is None else {
        at.top + at.data_row + n for n in lines_without_values(table, refresh)}  # fmt: skip
    for at_cell, (value, role, level, number_format) in list(at.cells.items()):
        if role != "value":
            continue
        if value is None and options.empty is not None and at_cell[0] not in bare:  # as typed
            at.cells[at_cell] = (options.empty, role, level, number_format)
        elif isinstance(value, xlio.ErrorCode) and options.error_text is not None:
            at.cells[at_cell] = (options.error_text or None, role, level, number_format)
    merges: list[str] = []
    if options.merge:
        has_columns = any(i >= 0 for i in table.column_fields)
        apart = not tabular_rows(table) and any(
            not table.fields[i].compact for i in table.row_fields if i >= 0)  # fmt: skip
        shape = tabular_rows(table), has_columns, apart
        ranges = _merged_labels(at, *shape)
        if not table.show_field_headers:
            whole = layout(dataclasses.replace(once, show_field_headers=True), refresh, date1904,
                           options.repeat)  # fmt: skip
            ranges = _merged_under(at, whole, _merged_labels(whole, *shape))
            for k in [
                k
                for k in at.cells
                if at.top <= k[0] < at.top + at.data_row
                and at.data_row < whole.data_row
                and k[1] >= at.left + at.data_column
            ]:
                value, role, level, form = at.cells[k]  # the header cells' formats stay there too
                if role in ("merged", "center"):
                    as_shown = whole.cells.get(k, (None, "center", 0, 0))[1]
                    role = "merged" if as_shown == "merged" else "center"
                    at.cells[k] = (value, role, level, form)
        if once is not table:  # the labels repeated stand in the merges' other cells
            for k, (value, _, level, form) in layout(table, refresh, date1904,
                                                     options.repeat).cells.items():  # fmt: skip
                if at.top < k[0] < at.top + at.data_row and at.cells[k][0] is None:
                    at.cells[k] = (value, at.cells[k][1], level, form)
        merges = [_range_ref(*m) for m in ranges]
    return refresh, at, merges


def _merged_under(at: Any, whole: Any, ranges: Sequence[Box]) -> list[Box]:
    """The merged labels of a table without its field headers, ``at``, from those with them.

    Where the row of the column fields' buttons goes, Excel merges the column labels where they
    would be with the row there, cut at the last header row: over the captions below them, which
    no longer show. The row labels move up with the table (capture ``pivot_hidden_merges``, both
    platforms).
    """
    up = whole.data_row - at.data_row
    last = at.top + at.data_row - 1
    out = []
    for top, left, bottom, right in ranges:
        if top >= whole.top + whole.data_row:
            out.append((top - up, left, bottom - up, right))
        elif top <= last and (top, left) != (min(bottom, last), right):
            out.append((top, left, min(bottom, last), right))
    return out


def _merges_inside(merges: Sequence[str], table: xlio.PivotTable) -> tuple[str, ...]:
    """The merged ranges inside a pivot table's location."""
    from xlio._clear import parse_box

    box = parse_box(table.location.ref)
    if box is None:
        return ()
    inside = []
    for m in merges:
        b = parse_box(m)
        if (
            b is not None
            and box[0] <= b[0]
            and b[2] <= box[2]
            and box[1] <= b[1]
            and b[3] <= box[3]
        ):
            inside.append(m)
    return tuple(inside)


def _merged_labels(
    at: Any, tabular: bool, columns: bool = True, apart: bool = False
) -> list[tuple[int, int, int, int]]:
    """A table's merged labels' ranges (``mergeItem``; capture ``pivot_layout_options``).

    Its cells are restyled as Excel styles them.

    The buttons centered; in the column header rows and the row-label columns of tabular form,
    each label centered (vertically too, wrapped) and each empty cell centered. A label merges
    down over the empty cells of its group, or across where the cells beside it are empty (a
    subtotal's or the grand total's); the innermost field's labels merge with nothing. With row
    labels in columns of their own and not all tabular (``apart``: outline form, or different forms)
    the empty cells beside the labels are centered and nothing merges there (captures
    ``pivot_mixed_forms``, ``pivot_hidden_merges``).
    """
    cells = at.cells
    first_row, first_column = at.top + at.data_row, at.left + at.data_column
    labels = range(at.left, first_column)  # the row-label columns
    # the rows of fields hidden under a collapsed column item: each merges across its columns
    hidden = {k for k, cell in cells.items() if cell[1] == "hidden"}
    heads: set[tuple[int, int]] = set()  # the first of each
    for r, c in sorted(hidden):
        if (r - 1, c) in heads or cells.get((r - 1, c), (None,))[0] is not None:
            heads.add((r, c))
    for k, (value, role, level, number_format) in list(cells.items()):
        if role == "button" and k[0] >= at.top:  # a page field's above stays as it is
            cells[k] = (value, "button_center", level, number_format)
    area = [(r, c) for r in range(at.top, first_row) for c in range(at.left, at.right + 1)]
    if tabular:
        area += [(r, c) for r in range(first_row, at.bottom + 1) for c in labels]
    for k in area:
        value, role, level, number_format = cells.get(k, (None, "plain", 0, 0))
        if role == "button_center":
            continue
        caption = not columns and k[1] >= first_column  # the values' caption: centered only
        label = (value is not None or k in heads) and not caption
        cells[k] = (value, "merged" if label else "center", 0, number_format)

    if apart:
        for k in [(r, c) for r in range(first_row, at.bottom + 1) for c in labels]:
            if cells.get(k, (None,))[0] is None:
                cells[k] = (None, "center", 0, 0)

    def empty(r: int, c: int) -> bool:
        return cells.get((r, c), (None,))[0] is None

    out: list[tuple[int, int, int, int]] = []
    last_head = first_row - 1  # the column fields' deepest labels' row
    for r in range(at.top + 1, last_head):  # column labels above the deepest
        for c in range(first_column, at.right + 1):
            if empty(r, c) and (r, c) not in heads:
                continue
            if (
                empty(r + 1, c) and (r + 1, c) not in hidden
            ):  # a subtotal's or the grand total's: down the header rows
                end = r + 1
                while end + 1 <= last_head and empty(end + 1, c):
                    end += 1
                out.append((r, c, end, c))
                continue
            end = c
            while end + 1 <= at.right and all(  # to the next label, its own row's or an outer's
                empty(a, end + 1) and (a, end + 1) not in heads for a in range(at.top + 1, r + 1)
            ):
                end += 1
            if end > c:
                out.append((r, c, r, end))
    if tabular:
        last = first_column - 1
        for r in range(first_row, at.bottom + 1):
            for c in range(at.left, last):  # the innermost field's column merges nothing
                if empty(r, c):
                    continue
                if empty(r, c + 1):  # a subtotal's or the grand total's line: across
                    end = c + 1
                    while end + 1 <= last and empty(r, end + 1):
                        end += 1
                    out.append((r, c, r, end))
                    continue
                end = r  # down to the next label, or a blank line
                while (
                    end + 1 <= at.bottom
                    and empty(end + 1, c)
                    and not all(empty(end + 1, k) for k in range(c + 1, first_column))
                ):  # capture pivot_hidden_merges, case rows_tab_shown
                    end += 1
                if end > r:
                    out.append((r, c, end, c))
    return out


@contextlib.contextmanager
def _all_or_nothing(sheets: Sequence[Sheet]) -> Iterator[None]:
    """Undo what the block changed on ``sheets`` and their styles if it raises.

    A pivot refresh checks what it can before it writes, but some refusals (a pivot format's
    differential format, say) come while its cells are laid; with this a refusal never leaves a
    table half written, nor formats added for it.
    """
    saved = [(s, dict(s._cells), list(s._steps), list(s._pivot_steps)) for s in sheets]
    rules = [(s, list(s._formats), [list(f.areas) for f in s._formats]) for s in sheets]
    styles = sheets[0]._styles()._edit if sheets and sheets[0]._styles is not None else None
    kept = None
    if styles is not None:
        kept = ({k: list(v) for k, v in styles.records.items()},
                {k: list(v) for k, v in styles._added.items()}, set(styles._sorted))  # fmt: skip
    try:
        yield
    except BaseException:
        for sheet, cells, steps, pivots in saved:
            sheet._cells.clear()
            sheet._cells.update(cells)
            sheet._steps[:] = steps
            sheet._pivot_steps[:] = pivots
        for sheet, formats, areas in rules:
            sheet._formats = formats
            for f, held in zip(formats, areas, strict=True):
                f.areas = held
        if styles is not None and kept is not None:
            records, added, ordered = kept
            for k, v in records.items():
                styles.records[k][:] = v
            for k, v in added.items():
                styles._added[k][:] = v
            styles._sorted.clear()
            styles._sorted.update(ordered)
        raise


def _check_pivot(
    table: xlio.PivotTable, refresh: PivotRefresh, driven: frozenset[str] = frozenset()
) -> None:
    """Refuse a pivot table outside the core subset, or a refresh that does not fit it.

    ``driven``: the fields slicers and timelines filter, whose items it needs too.
    """
    source = table.cache.source
    if source is None or source.type != "worksheet" or (source.ref is None and source.name is None):
        raise ValueError("a pivot table whose source is not a range of the workbook")
    rows = [i for i in table.row_fields if i >= 0]
    cols = [i for i in table.column_fields if i >= 0]
    for d in table.data_fields:  # average, max and min: capture pivot_fields
        if d.function not in (
            "sum",
            "count",
            "average",
            "max",
            "min",
            "product",
            "countNums",
            "stdDev",
            "stdDevp",
            "var",
            "varp",
        ):  # shown as any form
            raise ValueError(f"a data field summarized by {d.function} ({d.show_data_as})")
    if table.row_fields.count(-2) > 1 or table.column_fields.count(-2) > 1:
        raise ValueError("a pivot table with its values field twice")
    for f in table.cache.fields:  # grouped by ranges: capture pivot_group
        if (
            f.group is not None
            and (f.group.range is not None or f.group.discrete)
            and (f.name not in refresh.groups)
        ):  # by hand too (discretePr; capture pivot_group, case discrete)
            raise ValueError(f"the refresh gives no groups for field {f.name!r}")
    _check_calculated(table, refresh)
    # subtotals by function: captures pivot_options, pivot_tabular_functions
    names = [f.name for f in table.cache.fields if f.database_field]
    lengths = {len(refresh.source.get(n, ())) for n in names}
    if any(n not in refresh.source for n in names) or len(lengths) != 1:
        raise ValueError("the refresh's source needs every cache field's column, of one length")
    if set(refresh.groups) - {f.name for f in table.cache.fields if f.group is not None}:
        raise ValueError("the refresh groups a field the cache does not group")
    pages = [p.field for p in table.page_fields]
    axis = {table.fields[i].name for i in (*table.row_fields, *table.column_fields, *pages)
            if i >= 0}  # fmt: skip
    stored = {f.name for f in table.cache.fields if f.database_field}
    listed = (axis & stored) | {f.name for f in table.cache.fields
                                if f.database_field and f.group is not None}  # fmt: skip
    listed |= driven & stored
    if set(refresh.items) != axis | listed | driven or set(refresh.shared_items) != listed:
        raise ValueError("the refresh's items are not the pivot table's axis fields'"
                         + (" and its slicers' and timelines'" if driven else ""))  # fmt: skip
    for lines, fields, side in ((pairs(refresh.row_lines), rows, "row"),
                                (pairs(refresh.column_lines), cols, "column")):  # fmt: skip
        for members, kind in lines:
            if (
                kind not in ("item", "subtotal", "grand", *FUNCTIONS)
                or (kind == "grand") != (not members)
                or (len(members) > len(fields))
            ):
                raise ValueError(f"the refresh's {side} lines do not fit the table's fields")
            if len(members) > 1 and members[:-1] == (ALL_ITEMS,) * (len(members) - 1):
                members = members[-1:]  # the innermost field's: every item of the outer ones
                k0 = len(fields) - 1
            else:
                k0 = 0
            for k, position in enumerate(members, k0):
                name = table.fields[fields[k]].name
                count = len([i for i in refresh.items.get(name, ()) if i.type == "data"])
                if not 0 <= position < count:
                    raise ValueError(f"the refresh's {side} lines name an item field {name!r} "
                                     "lacks")  # fmt: skip


def _check_calculated(table: xlio.PivotTable, refresh: PivotRefresh) -> None:
    """Refuse a table with calculated items that Excel refuses to refresh.

    As it says then (capture ``pivot_calc_items``), in the order it checks.
    """
    if any(u.path == "calculatedItems/calculatedItem" for u in table.cache.unparsed):
        raise ValueError("a calculated item not in the form Excel writes")
    given = refresh.calculated_items
    stored = table.calculated_items
    if given and [(c.field, c.name) for c in given] != [(c.field, c.name) for c in stored]:
        raise ValueError("the refresh's calculated items are not the pivot cache's, in their order")
    if not stored:
        return
    for item in stored:
        if not given and not saved_form(item.formula):
            raise ValueError(f"the calculated item {item.name!r}, its formula {item.formula!r} not "
                             "in the form Excel saves (Region[East]+Region[West]): the refresh "
                             "needs its calculated_items, as computed")  # fmt: skip
    sources = [d.field for d in table.data_fields]
    if len(set(sources)) != len(sources):
        raise ValueError("a pivot table with calculated items and two data fields of one field, "
                         "which Excel does not refresh")  # fmt: skip
    if any(d.function in ("average", "stdDev", "stdDevp", "var", "varp")
           for d in table.data_fields):  # fmt: skip
        raise ValueError("a pivot table with calculated items and an average, standard deviation "
                         "or variance, which Excel does not refresh")  # fmt: skip
    if {p.field for p in table.page_fields} & {c.field for c in table.calculated_items}:
        raise ValueError("a page field with calculated items, which Excel does not refresh")
    if any(set(f.subtotals) - {"default"} for f in table.fields if f.axis is not None):
        raise ValueError("a pivot table with calculated items and subtotals by function, which "
                         "Excel does not refresh")  # fmt: skip


def _check_pages(table: xlio.PivotTable, refresh: PivotRefresh) -> None:
    """Refuse a page item given for another field, or one the field lacks."""
    pages = {table.fields[p.field].name for p in table.page_fields}
    for name, position in refresh.page_items.items():
        if name not in pages:
            raise ValueError(f"the refresh gives a page item for {name!r}, no page field")
        (stored,) = [f.items for f in table.fields if f.name == name]
        count = sum(i.type == "data" for i in stored or refresh.items.get(name, ()))
        if position is not None and not 0 <= position < count:
            raise ValueError(f"the refresh's page item {position} of field {name!r}, which has "
                             f"{count}")  # fmt: skip


def _pivot_xf(base: str, role: str, level: int, number_format: int) -> str:
    """The cell format Excel gives a pivot table's cell of ``role``.

    ``base``: the workbook's first cell format, whose alignment stays under the role's (a Normal
    style centered vertically, say: capture ``pivot_old_headers``).
    """
    attrs = dict(re.findall(r'(\w+)="([^"]*)"', base.split(">")[0]))
    head = (f'<xf numFmtId="{number_format}" fontId="{attrs.get("fontId", "0")}" '
            f'fillId="{attrs.get("fillId", "0")}" borderId="{attrs.get("borderId", "0")}" '
            f'xfId="{attrs.get("xfId", "0")}"')  # fmt: skip
    own: dict[str, str] = {}
    if role in ("button", "button_center"):  # merged labels' tables: pivot_layout_options
        head += ' pivotButton="1"'
    if role in ("button_center", "center"):
        own = {"horizontal": "center"}
    elif role == "merged":
        own = {"horizontal": "center", "vertical": "center", "wrapText": "1"}
    elif role in ("value", "label"):  # label: a tabular row label with its field's format
        head += ' applyNumberFormat="1"'
    elif role == "row":
        head += ' applyNumberFormat="1"' if number_format else ""
        own = {"horizontal": "left", **({"indent": str(level)} if level else {})}
    held = re.search(r"<alignment\b([^>]*)/>", base)
    given = {**dict(re.findall(r'(\w+)="([^"]*)"', held[1] if held else "")), **own}
    if own:
        head += ' applyAlignment="1"'
    if not given:
        return head + "/>"
    order = ("horizontal", "vertical", "textRotation", "wrapText", "indent")
    names = [*(n for n in order if n in given), *(n for n in given if n not in order)]
    return f"{head}><alignment " + " ".join(f'{n}="{given[n]}"' for n in names) + "/></xf>"


def _cache_holds(cache: xlio.PivotCache, refresh: PivotRefresh) -> bool:
    """Whether the cache holds the refresh's shared items and groups already."""
    return all(
        (f.name not in refresh.shared_items or tuple(refresh.shared_items[f.name]) == f.items)
        and refresh.groups.get(f.name, f.group) == f.group
        for f in cache.fields
    )


def _over_its_records(cache: xlio.PivotCache, refresh: PivotRefresh) -> None:
    """Refuse an edit's refresh computed from other values than the cache's records.

    Excel applies a filter or a calculation to the records it holds, not to the source's cells
    changed since.

    Raises:
        ValueError: A cache saved without its records, or other values.
    """
    names = [f.name for f in cache.fields if f.database_field]
    records = list(cache.records())
    if not records:
        raise ValueError("a pivot table whose cache was saved without its records: refresh it")
    if list(refresh.source) != names or any(
        list(column) != [r[k] for r in records] for k, column in enumerate(refresh.source.values())
    ):
        raise ValueError("the refresh's source is not the pivot cache's records, over which an "
                         "edit is computed (PivotCache.records)")  # fmt: skip


def _by_value(item: xlio.PivotItem) -> tuple[int, Any]:
    """Numbers in order, then dates, texts and the rest, as Excel sorts a field's items."""
    v = item.value
    if isinstance(v, bool) or v is None or isinstance(v, ErrorCode):
        return 3, str(v)
    if isinstance(v, (int, float)):
        return 0, v
    return (1, v) if isinstance(v, datetime.datetime) else (2, str(v).casefold())


_OF_AN_ITEM = ("difference", "percent", "percentDiff")  # shown relative to one item of a field


def _kept_off(step: _PivotStep) -> frozenset[str]:
    """The fields on no axis whose items a refresh keeps, where it empties the others.

    Those one of the table's own formats names, by its button perhaps, those with calculated items
    and those grouping adds (capture ``pivot_off_refresh``). A slicer's, and the dates and items a
    field groups, are the refresh's to give.
    """
    table = step.table
    named = {k for f in step.formats for k in (f.field, *(r.field for r in f.references))}
    named |= {c.field for c in table.calculated_items}
    named |= {k for k, f in enumerate(table.cache.fields)
              if f.group is not None and not f.database_field}  # fmt: skip
    return frozenset(f.name for k, f in enumerate(table.fields)
                     if k in named and f.axis is None and f.items)  # fmt: skip


def _based_off(step: _PivotStep) -> frozenset[str]:
    """The fields on no axis a value is shown relative to an item of.

    A refresh lists their items anew, the source's alone, sorted (capture ``pivot_off_base``).
    """
    table = step.table
    based = {d.base_field for d in table.data_fields if d.show_data_as in _OF_AN_ITEM}
    return frozenset(
        f.name for k, f in enumerate(table.fields) if k in based and f.axis is None and f.items
    )


def _off(steps: Sequence[_PivotStep]) -> tuple[frozenset[str], frozenset[str]]:
    """What a refresh does to the fields off its tables: the items ``kept``, and ``renewed``."""
    kept = frozenset[str]().union(*map(_kept_off, steps))
    renewed = frozenset[str]().union(*map(_based_off, steps)) - kept
    return kept | renewed, renewed


def _items_off(p: _PivotStep, cache: PivotRefresh, refresh: PivotRefresh) -> PivotRefresh:
    """The table's refresh with the items of its fields on no axis, by the cache's items.

    A field kept (:func:`_kept_off`) marks the items gone from the source and takes the new ones
    last, hidden beside hidden ones unless it includes new items; numbers grouped in place keep
    none (capture ``pivot_off_refresh``).
    """
    items = dict(refresh.items)
    for f, field in zip(p.table.fields, p.table.cache.fields, strict=True):
        if f.axis is not None:
            continue
        if f.name in items and not p.edits and f.name not in p.driven:
            group = field.group
            if group is not None and group.range is not None and field.database_field:
                items[f.name] = []
        if f.name not in p.kept or f.name in items:
            continue
        given = refresh.groups.get(f.name)
        if not field.database_field and given is not None:  # added by grouping
            values, seen = given.items, {identity(v) for v in given.items}
            new = _pivot_regroup.off_axis_items(given, f.items)
        else:
            values = tuple(cache.shared_items[f.name])
            mine = {c.name for c in p.table.calculated_items
                    if p.table.cache.fields[c.field].name == f.name}  # fmt: skip
            seen = {identity(v) for v in (*refresh.source[f.name], *mine)}
            new = tuple(xlio.PivotItem("data", k, v) for k, v in enumerate(values))
        if f.name in p.renewed:  # its numbers again, sorted (capture pivot_regroup, numbers_off),
            if f.items:  # or a value's base field's items (pivot_off_base)
                items[f.name] = sorted(new, key=_by_value)
            continue
        if given is not None and given.range is not None:  # groups in order, whatever their texts
            was = {i.index: i for i in f.items if i.type == "data"}
            items[f.name] = [
                i if (h := was.get(i.index)) is None
                else dataclasses.replace(i, hidden=h.hidden, caption=h.caption) for i in new
            ]  # fmt: skip
            continue
        shared = [identity(v) for v in values]
        held = [dataclasses.replace(i, index=shared.index(v), missing=v not in seen)
                for i in f.items if i.type == "data"
                for v in (identity(i.value),) if v in shared]  # fmt: skip
        places = {i.index for i in held}
        hides = any(i.hidden for i in held) and not f.include_new_items
        added = [dataclasses.replace(i, hidden=hides) for i in new if i.index not in places]
        items[f.name] = [*held, *added]
    return dataclasses.replace(refresh, items=items)


def _still_listed(p: _PivotStep, refresh: PivotRefresh) -> PivotRefresh:
    """The refresh with the values the cache lists of ``p.listed``, first seen first.

    In an edit, those of the fields no table has on an axis, which go at a refresh alone (capture
    ``pivot_field_moves``); at a refresh, those of the fields it keeps off the table, the ones gone
    from the source after the source's, and the calculated items last (``pivot_off_refresh``), or
    the source's alone for one a value is shown relative to (``pivot_off_base``).
    """
    shared = dict(refresh.shared_items)
    calculated = {(p.table.cache.fields[c.field].name, c.name) for c in p.table.calculated_items}
    for f in p.table.cache.fields:
        if f.name in shared or not f.database_field:
            continue
        if p.edits and f.items:
            shared[f.name] = f.items
        elif f.name in p.kept:
            seen = {identity(v): v for v in refresh.source[f.name]}
            values = list(seen.values())
            if f.name in p.renewed:  # none gone from the source
                shared[f.name] = tuple(values)
                continue
            own = [v for v in f.items if (f.name, v) in calculated]
            if p.table.cache.missing_items_limit != 0:
                values += [v for v in f.items if identity(v) not in seen and v not in own]
            shared[f.name] = tuple(values + own)
        elif f.name in p.listed:
            shared[f.name] = list({identity(v): v for v in reversed(refresh.source[f.name])
                                   }.values())[::-1]  # fmt: skip
    return dataclasses.replace(refresh, shared_items=shared)


def _with_own_cache(edit: PackageEdit, p: _PivotStep) -> _PivotStep:
    """The table's step over a pivot cache made for it, the one it shared left as it is.

    As Excel writes it (capture ``pivot_changes``, cases ``shared_source``, ``slicer_source``): the
    cache's fields go on, its number among the slicers' caches does not, and a slicer or timeline
    leaves the table unless it filters no other.
    """
    cache = edit.free_name("xl/pivotCache/pivotCacheDefinition{}.xml")
    records = edit.free_name("xl/pivotCache/pivotCacheRecords{}.xml")
    data = re.sub(rb'(<x14:pivotCacheDefinition\b[^>]*?)\spivotCacheId="\d+"', rb"\1", p.cache_data)
    data = re.sub(rb'(\sxr:uid=")[^"]*"', b'\\g<1>%s"' % _new_uid().encode(), data, count=1)
    edit.add(cache, data, CACHE_TYPE)
    edit.add(records, new_records_xml(), RECORDS_TYPE)  # the refresh's, as any cache's
    rid = edit.relate(cache, records, f"{_REL}/pivotCacheRecords")
    data = re.sub(rb'\sr:id="[^"]*"', f' r:id="{rid}"'.encode(), data, count=1)
    edit.set(cache, data)
    workbook, book = p.workbook, edit.read(p.workbook)
    ids = re.findall(rb"<(?:[\w.-]+:)?pivotCache\b[^>]*?\bcacheId=\"(\d+)\"", book)
    number = max(map(int, ids), default=0) + 1
    edit.set(workbook, _with_pivot_cache(
        book, number, edit.relate(workbook, cache, f"{_REL}/pivotCacheDefinition")))  # fmt: skip
    rels = rels_part(p.part)
    old, new = (posixpath.relpath(n, posixpath.dirname(p.part)).encode() for n in (p.cache, cache))
    held = edit.read(rels)
    absolute = f"/{p.cache}".encode()
    edit.set(rels, held.replace(b'Target="%s"' % old, b'Target="%s"' % new).replace(
        b'Target="%s"' % absolute, b'Target="%s"' % new))  # fmt: skip
    table = re.sub(rb'(\bcacheId=")\d+"', f'\\g<1>{number}"'.encode(), p.table_data, count=1)
    here = (p.sheet.casefold(), p.table.name.casefold())
    drivers: list[xlio.SlicerCache | xlio.TimelineCache] = [*p.slicers, *p.timelines]
    for driver in drivers:
        rest = tuple(k for k in driver.tables if (k[0].casefold(), k[1].casefold()) != here)
        if rest and len(rest) < len(driver.tables):
            after = dataclasses.replace(driver, tables=rest)
            edit.set(driver.part, _slicer_write.connected(
                edit.read(driver.part), driver, after, p.sheet_ids))  # fmt: skip
    return p._replace(cache=cache, records=records, table_data=table, cache_data=data,
                      slicers=(), timelines=(), driven=frozenset())  # fmt: skip


def _records_saved(edit: PackageEdit, cache: str, records: str | None) -> str | None:
    """The cache's records part as "Save source data with file" has it: gone, or there.

    Off (``saveData="0"``), Excel saves no records, the definition naming none (capture
    ``pivot_table_options``, case ``unsaved``); on, a cache that has none gets a part, empty until
    a refresh fills it. Returns the part, ``None`` where there is none.
    """
    data = unprefixed(edit.read(cache))
    head = re.search(rb"<pivotCacheDefinition\b[^>]*>", data)
    if head is None:
        return records
    saved = re.search(rb'\ssaveData="(?:0|false)"', head[0]) is None
    held = records is not None and edit.exists(records)
    if saved == held:
        return records
    if not saved:
        assert records is not None
        edit.remove(records)
        tag = re.sub(rb'\sr:id="[^"]*"', b"", head[0])
    else:
        records = edit.free_name("xl/pivotCache/pivotCacheRecords{}.xml")
        edit.add(records, new_records_xml(), RECORDS_TYPE)
        rid = edit.relate(cache, records, f"{_REL}/pivotCacheRecords")
        tag = re.sub(rb'\sr:id="[^"]*"', b"", head[0])
        if b"xmlns:r=" not in tag:
            tag = tag.replace(b"<pivotCacheDefinition",
                              f'<pivotCacheDefinition xmlns:r="{_REL}"'.encode(), 1)  # fmt: skip
        tag = tag[:-1] + f' r:id="{rid}">'.encode()
    edit.set(cache, data[: head.start()] + tag + data[head.end() :])
    return records if saved else None


def _readdress(edit: PackageEdit, p: _PivotStep) -> None:
    """What names a table renamed or moved to another sheet, as Excel writes it.

    Its slicers' and timelines' caches and the sheets' relationships (capture ``pivot_moved``).
    """
    from xlio._pivot_change import readdressed

    to = p.sheet if p.moved is None else p.moved[2]
    old = p.sheet_ids[p.sheet.casefold()], p.table.name
    new = p.sheet_ids[to.casefold()], p.table.name if p.renamed is None else p.renamed
    for found in p.views:
        edit.set(found.part, readdressed(edit.read(found.part), old, new))
    if p.moved is not None:
        source, target, _ = p.moved
        for rid, _, part, external in edit.relationships(source):
            if part == p.part and not external:
                edit.set(rels_part(source), re.sub(
                    rb'<(?:\w+:)?Relationship\b[^>]*\bId="' + rid.encode() + rb'"[^>]*/>', b"",
                    edit.read(rels_part(source)), count=1))  # fmt: skip
        edit.relate(target, p.part, f"{_REL}/pivotTable")


def _value_cells(p: _PivotStep) -> Box | None:
    """Where a pivot table laid out holds its values; ``None`` where it has none."""
    at = p.layout
    box = (at.top + at.data_row, at.left + at.data_column, at.bottom, at.right)
    return box if box[0] <= box[2] and box[1] <= box[3] and p.table.data_fields else None


def _own_boxes(table: xlio.PivotTable) -> list[Box]:
    """Where a pivot table is drawn: its location, and its page fields above."""
    from xlio._clear import parse_box

    box, place = parse_box(table.location.ref), table.location
    if box is None:
        raise ValueError("the pivot table has no location")
    out: list[Box] = [box]
    if place.rows_per_page:
        out.append((max(1, box[0] - 1 - place.rows_per_page), box[1], box[0] - 2,
                    box[1] + 3 * max(place.columns_per_page, 1) - 2))  # fmt: skip
    return out


def _write_pivot(
    edit: PackageEdit,
    p: _PivotStep,
    platform: str = "windows",
    rules: Mapping[int, int] = {},
    late: Mapping[int, _pivot_rules.Change] = {},
) -> None:
    """The refresh's cache definition, records and table definition, written into ``edit``.

    ``rules``: the new priorities of its conditional formats. ``late``: those changed since.
    """
    if p.own_cache:
        p = _with_own_cache(edit, p)
    assert p.refresh is not None
    assert p.when is not None
    names = [f.name for f in p.table.cache.fields]
    stored = [f.name for f in p.table.cache.fields if f.database_field]
    count = len(p.refresh.source[stored[0]]) if stored else 0
    cache = _still_listed(p, p.cache_refresh or p.refresh)
    if p.writes_cache and not (p.edits and not p.rebuilt and _cache_holds(p.table.cache, cache)):
        data = cache_xml(p.cache_data if p.rebuilt else edit.read(p.cache), cache, names, count,
                         p.when, cache.calculated_items or p.table.calculated_items,
                         stamps=not p.edits)  # fmt: skip
        if (
            platform == "windows"
            and not p.edits
            and b"lastRefreshFeature" not in (edit.read(p.cache))
        ):  # Windows' refresh drops it from a cache without this, as Excel for Mac saves one
            # (captures pivot_group, pivot_group_changes)
            data = re.sub(rb'<ext uri="\{DA1E1B2C-A1EE-400B-A0BD-712935E3C959\}".*?</ext>', b"",
                          data, flags=re.S)  # fmt: skip
        edit.set(p.cache, data)
        stored_records = _records_saved(edit, p.cache, p.records)
        if stored_records is not None and edit.exists(stored_records):
            edit.set(stored_records, records_xml(edit.read(stored_records), cache, names, count))
    if p.writes_cache and p.after is not None:
        slicers, timelines = p.stored or (p.slicers, p.timelines)
        for s0, s1 in zip(slicers, p.after.slicers, strict=True):
            if s1 != s0 or not p.edits:
                data = _slicer_write.slicer_xml(edit.read(s0.part), s0, s1, p.sheet_ids)
                edit.set(s0.part, data)
        for t0, t1 in zip(timelines, p.after.timelines, strict=True):
            if t1 != t0 or not p.edits:
                data = _slicer_write.timeline_xml(edit.read(t0.part), t0, t1, p.sheet_ids)
                edit.set(t0.part, data)
    refresh = _items_off(p, cache, p.refresh)
    data = table_xml(p.table_data if p.rebuilt or p.rebuilt_table else edit.read(p.part), p.table,
                     refresh, p.layout, edits=p.edits)  # fmt: skip
    data = re.sub(
        rb'(<(?:\w+:)?pivotTableDefinition\b[^>]*?)\sindent="1"', rb"\1", data, count=1
    )  # the default, which Excel's refresh drops (capture pivot_classic)
    if p.formats:  # renumbered (captures pivot_missing_formats, pivot_more_formats), column
        from xlio._pivot_formats import positioned_xml, remapped_xml  # records placed

        data = positioned_xml(remapped_xml(data, p.table, p.refresh), p.table)
    table, refreshed = p.table, p.refresh
    data = _pivot_moves.conditions(
        data, lambda a: renumbered(a, table, refreshed, ordered=True), True
    )
    data = _pivot_moves.with_rules(data, _pivot_rules.areas_of(late))
    data = _pivot_moves.conditions(data, lambda a: a, priorities=rules)
    if p.drops_formats:
        data = re.sub(rb"<formats\b[^>]*/>|<formats\b.*?</formats>", b"", data, count=1, flags=re.S)
    if p.driven:
        sliced = _slicer_write.driven_fields(p.sheet, p.table, p.slicers)
        mine = [t for t in p.timelines if _slicer_write.filters_table(t, p.sheet, p.table)]
        data = _slicer_write.page_fields(data, p.table, p.refresh, sliced)
        data = _slicer_write.date_filters(data, p.table, mine, sliced, p.date1904,
                                          moves=not p.edits or p.regroups)  # fmt: skip
    if p.table.filters:
        data = _pivot_filters.refreshed(data, p.table, p.refresh, p.when.date(), p.date1904)
    if p.renamed is not None:
        named = f' name="{_esc(p.renamed)}"'.encode()
        data = re.sub(rb'(<pivotTableDefinition\b[^>]*?)\sname="[^"]*"',
                      lambda m: m[1] + named, data, count=1)  # fmt: skip
    edit.set(p.part, data)
    if p.renamed is not None or p.moved is not None:
        _readdress(edit, p)


_REL = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"


def _add_joined_pivot(
    edit: PackageEdit, workbook: str, sheet: str, a: _PivotAdd, cache: str
) -> None:
    """A new pivot table's part on a pivot cache that is there, which lists its fields' values.

    Who refreshed the cache and when stay (capture ``pivot_join``).
    """
    data = unprefixed(edit.read(cache))
    held = read_cache(xml.etree.ElementTree.fromstring(data), cache, None)
    records = next((t for _, kind, t, external in edit.relationships(cache)
                    if not external and kind.endswith("/pivotCacheRecords")), None)  # fmt: skip
    names = [f.name for f in held.fields]
    shared = _pivot_join.listed(held, a.refresh)
    if any(tuple(shared[f.name]) != f.items for f in held.fields if f.name in shared):
        groups = {f.name: f.group for f in held.fields if f.group is not None
                  and (f.group.range is not None or f.group.discrete)}  # fmt: skip
        refresh = dataclasses.replace(a.refresh, shared_items=shared, groups=groups)
        count = len(next(iter(refresh.source.values())))
        edit.set(cache, cache_xml(data, refresh, names, count, a.when, held._calculated,
                                  stamps=False))  # fmt: skip
        if records is not None:
            edit.set(records, records_xml(edit.read(records), refresh, names, count))
    book = edit.read(workbook)
    rid = next(r for r, _, t, external in edit.relationships(workbook)
               if t == cache and not external)  # fmt: skip
    entry = next(m[0] for m in re.finditer(rb"<(?:[\w.-]+:)?pivotCache\b[^>]*>", book)
                 if b'"%s"' % rid.encode() in m[0])  # fmt: skip
    number = re.search(rb'\bcacheId="(\d+)"', entry)
    assert number is not None
    part = edit.free_name("xl/pivotTables/pivotTable{}.xml")
    order = [f.name for f in a.table.cache.fields]
    table, build = a.table_data, a.table
    if order != names:  # the cache's fields in their own order
        table = rebuilt_table(table, [order.index(n) for n in names])
        build = read_pivot_table(xml.etree.ElementTree.fromstring(table), part, held)
    table = table.replace(b'cacheId="0"', b'cacheId="%s"' % number[1], 1)
    # the fields grouping added and the table does not place list their groups as stored
    items = {f.name: [xlio.PivotItem("data", k, v) for k, v in enumerate(f.group.items)]
             for f in held.fields if f.group is not None and not f.database_field}  # fmt: skip
    given = dataclasses.replace(a.refresh, items={**items, **a.refresh.items})
    edit.add(part, table_xml(table, build, given, a.layout), TABLE_TYPE)
    edit.relate(part, cache, f"{_REL}/pivotCacheDefinition")
    edit.relate(sheet, part, f"{_REL}/pivotTable")


def _add_pivot(edit: PackageEdit, workbook: str, sheet: str, a: _PivotAdd) -> str:
    """A new pivot table's parts and relationships, and its cache listed in the workbook.

    Returns the cache's part.
    """
    cache = edit.free_name("xl/pivotCache/pivotCacheDefinition{}.xml")
    records = edit.free_name("xl/pivotCache/pivotCacheRecords{}.xml")
    part = edit.free_name("xl/pivotTables/pivotTable{}.xml")
    names = [f.name for f in a.table.cache.fields]
    count = len(a.refresh.source[names[0]])
    edit.add(cache, a.cache, CACHE_TYPE)
    edit.add(records, records_xml(new_records_xml(), a.refresh, names, count), RECORDS_TYPE)
    rid = edit.relate(cache, records, f"{_REL}/pivotCacheRecords")
    data = a.cache.replace(f'r:id="{RECORDS_PLACEHOLDER}"'.encode(), f'r:id="{rid}"'.encode(), 1)
    edit.set(cache, cache_xml(data, a.refresh, names, count, a.when, a.table.calculated_items))
    book = edit.read(workbook)
    ids = [
        int(i) for i in re.findall(rb"<(?:[\w.-]+:)?pivotCache\b[^>]*?\bcacheId=\"(\d+)\"", book)
    ]
    cache_id = max(ids, default=0) + 1
    book_rid = edit.relate(workbook, cache, f"{_REL}/pivotCacheDefinition")
    edit.set(workbook, _with_pivot_cache(edit.read(workbook), cache_id, book_rid))
    table = a.table_data.replace(b'cacheId="0"', f'cacheId="{cache_id}"'.encode(), 1)
    edit.add(part, table_xml(table, a.table, a.refresh, a.layout), TABLE_TYPE)
    edit.relate(part, cache, f"{_REL}/pivotCacheDefinition")
    edit.relate(sheet, part, f"{_REL}/pivotTable")
    _records_saved(edit, cache, records)
    return cache


# The workbook's children after pivotCaches (ECMA-376 Part 1, 18.2.27).
_AFTER_PIVOT_CACHES = (b"smartTagPr", b"smartTagTypes", b"webPublishing", b"fileRecoveryPr",
                       b"webPublishObjects", b"extLst")  # fmt: skip


def _with_pivot_cache(book: bytes, cache_id: int, rid: str) -> bytes:
    """The workbook part with ``<pivotCache cacheId="cache_id" r:id="rid"/>`` listed."""
    root = re.search(rb"<(?P<p>[\w.-]+:)?workbook\b[^>]*>", book)
    if root is None:
        raise ValueError("the workbook part is not as Excel writes it")
    prefix = root["p"] or b""
    declared = re.search(rb'xmlns:([\w.-]+)="' + _REL.encode() + rb'"', root[0])
    if declared is not None:
        entry = b'<%spivotCache cacheId="%d" %s:id="%s"/>' % (prefix, cache_id, declared[1],
                                                              rid.encode())  # fmt: skip
    else:
        entry = b'<%spivotCache cacheId="%d" xmlns:r="%s" r:id="%s"/>' % (
            prefix, cache_id, _REL.encode(), rid.encode())  # fmt: skip
    end = re.search(rb"</" + re.escape(prefix) + rb"pivotCaches>", book)
    if end is not None:
        return book[: end.start()] + entry + book[end.start() :]
    book = re.sub(rb"<" + re.escape(prefix) + rb"pivotCaches\s*/>", b"", book, count=1)
    made = b"<%spivotCaches>%s</%spivotCaches>" % (prefix, entry, prefix)
    for tag in _AFTER_PIVOT_CACHES:
        found = re.compile(rb"<" + re.escape(prefix) + tag + rb"\b").search(book, root.end())
        if found is not None:
            return book[: found.start()] + made + book[found.start() :]
    last = book.rindex(b"</")
    return book[:last] + made + book[last:]


def _is_chart(name: str | None, part: str | None, its_name: str | None, its_part: str) -> bool:
    """Whether a chart is the one a name, case aside, or a part gives."""
    if name is None:
        return its_part == part
    return (its_name or "").casefold() == name.casefold()


def _pivot_charts(reading: xlio.Workbook, sheet: str, name: str) -> list[str]:
    """The parts of the charts that show the pivot table ``name`` of ``sheet``."""
    out = []
    for part in reading.parts:
        if not re.search(r"/charts?/[^/]+\.xml$|/chartEx[^/]*\.xml$", part):
            continue
        for e in reading.parts.xml(part).iter():
            if e.tag.rsplit("}", 1)[-1] != "pivotSource":
                continue
            named = next((c.text or "" for c in e if c.tag.rsplit("}", 1)[-1] == "name"), "")
            at, _, table = named.rpartition("]")[2].rpartition("!")
            if (at.strip("'").replace("''", "'").casefold(), table.casefold()) == (
                    sheet.casefold(), name.casefold()):  # fmt: skip
                out.append(part)
                break
    return out


def _following(data: bytes, part: str, to: _Followed) -> bytes:
    """A pivot chart's part after its table was renamed or moved, as Excel writes it.

    Its ``pivotSource`` gives the table's new name and sheet, the sheet's name never quoted, and
    each reference to the cells the table stood on moves with them; its caches and every other
    byte stay (capture ``pivot_chart_moved``, both platforms). The workbook's file name in it
    stays too: it is the saved file's, which is not known here.
    """
    from xlio._clear import parse_box

    chart = _charts.read_chart(data, part, 1 << 62)
    book = (chart.pivot_source or "").rpartition("]")
    moved = {}
    for held in chart.references:
        sheet, _, cells = held.text.rpartition("!")
        box = parse_box(cells)
        if box is None or not _is_sheet(sheet, to.sheet):
            continue
        if not (to.whole[0] <= box[0] and box[2] <= to.whole[2]
                and to.whole[1] <= box[1] and box[3] <= to.whole[3]):  # fmt: skip
            continue
        new = _absolute((box[0] + to.rows, box[1] + to.columns,
                         box[2] + to.rows, box[3] + to.columns))  # fmt: skip
        text = f"{_quoted_sheet(to.to)}!{new}"
        if text != held.text and (to.rows or to.columns or to.to != to.sheet):
            moved[held.where] = text
    data = _charts.with_changes(data, part, moved)
    return _charts.with_pivot_source(data, part, f"{book[0]}{book[1]}{to.to}!{to.name}")


def _is_sheet(written: str, name: str) -> bool:
    """Whether the sheet a reference names, quoted or not, is ``name``."""
    if written.startswith("'") and written.endswith("'"):
        written = written[1:-1].replace("''", "'")
    return written.casefold() == name.casefold()


def _absolute(box: Box) -> str:
    """``$A$1:$B$2``, or ``$A$1`` for one cell."""
    return re.sub(r"([A-Z]+)(\d+)", r"$\1$\2", ref_of(box))


def _unlinked(data: bytes, part: str) -> bytes:
    """A pivot chart's part made a plain chart's, as Excel writes it when its table goes.

    Its ``pivotSource`` goes. Where every series' values hold a cache (as in each file Excel
    saved), the series hold literals of their caches: the name as text, the category labels,
    the values, a blank one as 0, in ``General``, and so is each axis whose number format is its
    source's. Where one does not, each series' name becomes an empty text,
    its categories a ``multiLvlStrRef`` of the reference they held, its values the reference
    they held (capture ``pivot_chart_unlink``, both platforms). Every other byte is kept as
    stored, the pivot formats (``pivotFmts``) included.
    """
    chart = _charts.read_chart(data, part, 1 << 62)
    contents: dict[str, _charts.DataChange] = {}
    caches: dict[str, Any] = {}
    cached = all(s.val is None or s.val.reference is None or s.val.cache is not None
                 for s in chart.series)  # fmt: skip
    for series in chart.series:
        for held in (series.tx, series.cat, series.val):
            if held is None or (held.reference is None and held is not series.tx):
                continue
            if held is series.tx:
                name = _label_points(held.cache) if cached else ()
                if held.reference is not None or not cached:
                    text = name[0].text if name else ""
                    contents[held.where] = _charts.DataChange("v", text=text)
            elif cached and held.cache is not None:
                contents[held.where] = _literal(held.cache, blanks=held is series.val)
            elif held is series.cat:
                contents[held.where] = _charts.DataChange("multiLvlStrRef", held.reference)
            elif held.cache is not None:
                caches[held.where] = None
    data = _charts.with_changes(data, part, caches=caches, contents=contents,
                                removals=["pivotSource"])  # fmt: skip
    return _charts.with_general_axes(data, part) if cached else data


def _literal(cache: Any, *, blanks: bool) -> _charts.DataChange:
    """A cache as the literal Excel writes of it; with ``blanks``, a point it lacks is 0."""
    if not isinstance(cache, xlio.NumCache):
        points = _label_points(cache)
        return _charts.DataChange("strLit", cache=xlio.StrCache(cache.count, points))
    held = {p.idx: p.text for p in cache.points}
    count = cache.count or 0
    # a count past a sheet's rows is no cache of cells: its points alone
    given = range(count) if blanks and count <= 1_048_576 else sorted(held)
    numbers = tuple(xlio.CachePoint(i, held.get(i, "0")) for i in given)
    return _charts.DataChange("numLit", cache=xlio.NumCache("General", cache.count, numbers))


def _label_points(cache: Any) -> tuple[xlio.CachePoint, ...]:
    """A cache's points as one level of labels.

    A multi-level cache's labels are joined by a space, the outer level first, each outer label
    standing for the points after it until the next (capture ``pivot_chart_unlink``).
    """
    if cache is None:
        return ()
    if not isinstance(cache, xlio.MultiLevelStrCache):
        return tuple(xlio.CachePoint(p.idx, p.text) for p in cache.points)
    if not cache.levels:
        return ()
    inner, *rest = cache.levels
    outer = [{p.idx: p.text for p in level} for level in reversed(rest)]
    starts = sorted({p.idx for p in inner}.union(*outer))
    over = [""] * len(outer)
    texts = {p.idx: p.text for p in inner}
    labels = []
    for idx in starts:
        over = [level.get(idx, held) for level, held in zip(outer, over, strict=True)]
        if idx in texts:
            labels.append(xlio.CachePoint(idx, " ".join(t for t in (*over, texts[idx]) if t)))
    return tuple(labels)


def _remove_pivots(
    edit: PackageEdit, workbook: str, reading: xlio.Workbook, removed: Sequence[_PivotStep]
) -> None:
    """The pivot tables' parts removed, and each cache nothing reads any more.

    A slicer's or a timeline's cache reads the pivot cache, connected to a table or not (capture
    ``pivot_remove``).
    """
    for step in removed:
        edit.remove(step.part)
    gone = {step.part for step in removed}
    left = [t for s in reading.sheets if s.kind == "worksheet" for t in s.pivot_tables
            if t.part not in gone]  # fmt: skip
    for cache, step in {step.cache: step for step in removed}.items():
        if any(t.cache.part == cache for t in left):
            continue
        rids = [rid for rid, _, target, external in edit.relationships(workbook)
                if target == cache and not external]  # fmt: skip
        book = edit.read(workbook)
        slicers = any(edit.exists(c.part) for c in step.slicers)
        if slicers or any(edit.exists(c.part) for c in step.timelines):
            for rid in rids:
                book = _slicer_parts.views_alone(book, rid, slicers)
        else:
            edit.remove(cache)
            if step.records is not None and edit.exists(step.records):
                edit.remove(step.records)
            book = edit.read(workbook)
            for rid in rids:
                book = without_empty(book, b"pivotCache", b"id", rid)
        edit.set(workbook, _slicer_parts.without_empty_caches(book))


def _given(change: ColumnChange | RowChange) -> dict[str, object]:
    """A line change's fields as keyword arguments, to carry them into a reset."""
    return {f.name: getattr(change, f.name) for f in dataclasses.fields(change)}


def _without_table_part(data: bytes, rid: str) -> bytes:
    """A sheet part without the ``<tablePart>`` of relationship ``rid``.

    ``<tableParts>`` is recounted, or goes when it empties.
    """
    one = re.compile(
        rb"<(?:[\w.-]+:)?tablePart\b[^>]*?\bid=\"" + re.escape(rid.encode()) + rb"\"[^>]*/>"
    )
    data = one.sub(b"", data, count=1)
    block = re.compile(rb"<((?:[\w.-]+:)?)tableParts\b[^>]*?(?:/>|>(.*?)</\1tableParts>)", re.S)

    def recount(m: re.Match[bytes]) -> bytes:
        n = len(re.findall(rb"<(?:[\w.-]+:)?tablePart\b", m[2] or b""))
        if not n:
            return b""
        return re.sub(rb'\bcount="\d+"', b'count="%d"' % n, m[0], count=1)

    return block.sub(recount, data, count=1)


def _declares_revision(edit: PackageEdit, part: str) -> bool:
    """Whether the sheet's root declares the revision namespace (``xr``)."""
    return _declares(edit, part, _REVISION)


def _declares(edit: PackageEdit, part: str, declaration: bytes) -> bool:
    """Whether the sheet's root holds ``declaration`` (``xmlns:xr="..."``)."""
    with edit.open_part(part) as stream:
        head = stream.read(1 << 16)
    root = re.search(rb"<(?:[\w.-]+:)?worksheet\b[^>]*>", head)
    return root is not None and declaration in root[0]


def _range_ref(r1: int, c1: int, r2: int, c2: int) -> str:
    if not (1 <= r1 <= r2 <= 1_048_576 and 1 <= c1 <= c2 <= 16_384):
        raise ValueError(f"not a range of cells: rows {r1} to {r2}, columns {c1} to {c2}")

    def letters(col: int) -> str:
        out = ""
        while col:
            col, rest = divmod(col - 1, 26)
            out = chr(65 + rest) + out
        return out

    return f"{letters(c1)}{r1}:{letters(c2)}{r2}"


_XML_ILLEGAL = re.compile("[\x00-\x08\x0b\x0c\x0e-\x1f\ud800-\udfff\ufffe\uffff]")


class Chart:
    """A chart part as an edit changes it (from :meth:`Package.chart`).

    Each change names an element by its place (``where``, as ``xlio.Chart.references``
    gives it); when the package is written, that element's bytes are replaced and every other
    byte of the part is kept as stored.
    """

    def __init__(self, package: Package, part: str) -> None:
        self._package = package
        self.part = part

    def set_reference(self, where: str, text: str) -> None:
        """Give the reference at ``where`` (an ``f`` or ``sqref`` element) the text ``text``.

        The text is written as given, with ``&``, ``<`` and ``>`` escaped. Checked when the
        package is written: ``KeyError`` where the part has no ``f`` or ``sqref`` element at
        ``where``.

        Raises:
            ValueError: The text holds a character XML cannot.
        """
        _xml_text(where, text)
        self._changes().references[where] = text

    def set_cache(
        self, where: str, cache: xlio.NumCache | xlio.StrCache | xlio.MultiLevelStrCache | None
    ) -> None:
        """Give the reference that the data element at ``where`` holds the cache ``cache``.

        ``where`` is a series' data element (``ChartData.where``: ``.../ser/val``). The cache is
        written as given: ``formatCode``, ``ptCount`` and the points in order, each with its own
        ``formatCode`` if it has one (a multi-level cache's levels in the order given); its
        reference and extensions stay as stored, and so does anything else the old cache held
        (its ``extLst``). ``None`` removes the cache. Checked when the package is written:
        ``KeyError`` where the element holds no reference.

        Raises:
            ValueError: A point's index is below 0, out of order, used twice or past the
                cache's count, or a text holds a character XML cannot.
        """
        if cache is not None:
            _charts.checked(cache)
            _cache_text(where, cache)
        self._changes().caches[where] = cache

    def set_data(
        self,
        where: str,
        type: str,  # noqa: A002 - the element's name, as ChartData.type
        *,
        reference: str | None = None,
        cache: xlio.NumCache | xlio.StrCache | xlio.MultiLevelStrCache | None = None,
        text: str | None = None,
        keep_extensions: bool = True,
    ) -> None:
        """Make the data element at ``where`` hold a new reference, literal or typed name.

        ``type`` names what it holds, as ``ChartData.type``: ``numRef``, ``strRef`` or
        ``multiLvlStrRef`` (the reference's text ``reference``, written as given, ``#REF!``
        included, and its ``cache`` or none), ``numLit`` or ``strLit`` (the points of
        ``cache``, a ``NumCache`` or a ``StrCache``), or ``v`` (the name ``text``). With
        ``keep_extensions``, the extensions of the reference it held go into the new one.

        Raises:
            ValueError: ``type`` is none of these, its cache does not match it, or a cache or
                text cannot be written.
        """
        if type not in _charts._TYPES:
            raise ValueError(f"a data element holds one of {', '.join(_charts._TYPES)}: {type!r}")
        for given in (reference, text):
            if given is not None:
                _xml_text(where, given)
        if cache is not None:
            _charts.checked(cache)
            _cache_text(where, cache)
        change = _charts.DataChange(type, reference, cache, text, keep_extensions)
        self._changes().contents[where] = change

    def set_extension(
        self,
        where: str,
        uri: str,
        content: bytes | None,
        namespaces: Mapping[str, str] | None = None,
    ) -> None:
        """Write the extension ``uri`` into the ``extLst`` of the element at ``where``.

        ``content`` is the extension's children as XML (``b"<c15:filteredSeriesTitle>..."``),
        written as given inside an ``ext`` element whose ``uri`` is ``uri`` and which declares
        ``namespaces`` (prefix to URI); an ``ext`` of that ``uri`` the element holds is replaced,
        and the element is given an ``extLst`` where it has none. ``None`` removes the extension.
        Checked when the package is written: ``ValueError`` where the extension is not XML.
        """
        given = None if content is None else _charts.ExtensionChange(
            uri, content, tuple((namespaces or {}).items()))  # fmt: skip
        self._changes().extensions[where, uri] = given

    def add_series(self, group: str) -> str:
        """Add a series to the chart group at ``group``; returns its place.

        As Excel formats the series of a bar, line, scatter, area or radar chart it inserts
        (captures ``chart_template_series`` and ``chart_kind_changes``, both platforms): a copy
        of the group's first series, its ``idx`` and ``order`` one past the chart's highest, its
        ``c16:uniqueId`` the chart's own with the series' number, and its color the one the
        chart's colors part gives its position: the part's colors in turn, then each again with
        the part's next variation (Excel's default colors part where the chart has none). In a
        stored chart without a style part the new series has no look, labels or points of its
        own, as Excel writes it (capture ``chart_change``). Its name, categories and values are
        the first series' until :meth:`set_data` changes them, at the place returned
        (``.../barChart/ser[1]``). A pie's or doughnut's series is colored by point, as Excel
        inserts its further rings (capture ``chart_insert_axis``, both platforms): the first
        series' points copied with their colors, every ring alike; in a chart this package adds,
        each series of such a group has a point for each value of its cache, in the color of its
        position, when the package is written.

        Raises:
            KeyError: ``group`` is no chart group of the part, or it holds no series to copy.
            ValueError: A group of another type than a bar, line, scatter, area, radar, pie or
                doughnut chart, whose added series Excel was not recorded formatting.
        """
        data = self._package._edit.read(self.part)
        _, places = _charts.spans(data, self.part)
        if f"{group}/ser" not in places:
            raise KeyError(f"{self.part}: no chart group with a series at {group!r}")
        kind = re.fullmatch(r"chart/plotArea/(\w+?)(?:\[\d+\])?", group)
        if kind is None or kind[1] not in _charts.SERIES_ADDED:
            raise ValueError(f"a series added to {group!r}: recorded for a bar, line, scatter, "
                             "area, radar, pie or doughnut chart group only")  # fmt: skip
        held = sum(1 for p in places if re.fullmatch(re.escape(group) + r"/ser(?:\[\d+\])?", p))
        changes = self._changes()
        count = held + changes.series.count(group)
        changes.series.append(group)
        return f"{group}/ser[{count}]"

    def set_legend(self, position: Literal["r", "l", "t", "b", "tr"] | None) -> None:
        """Show the chart's legend at ``position`` (``legendPos``), or none (``None``).

        As Excel's Add Chart Element > Legend does, and for the top right (``tr``) its Format
        Legend pane (capture ``chart_features``, both platforms): a legend the chart has changes
        its position alone; a new one goes after the
        plot area, without overlay, its look from the chart's style part's legend entry. Without
        a style part, a chart this edit added takes Excel's look for its default style, and a
        stored chart's legend no look, as Excel writes it (capture ``chart_change``).
        ``None`` removes the legend.

        Raises:
            ValueError: Another position.
        """
        if position not in ("r", "l", "t", "b", "tr", None):
            raise ValueError(f"a legend's position is r, l, t, b or tr: {position!r}")
        self._changes().legend = position

    def set_title(
        self, where: str = "chart", *, text: str | None = None, reference: str | None = None
    ) -> None:
        """Give the chart's title, or an axis's, a text or a cell's reference, or remove it.

        ``where`` is ``chart`` or an axis's place (``chart/plotArea/valAx``). As Excel's Add Chart
        Element > Chart Title and Axis Titles, typed text or a typed reference, do (capture
        ``chart_features``, and for a chart a file holds ``chart_change``; both
        platforms): another text changes a typed title's text alone, and a title's look goes
        with it between text and reference (the reference's cache none: :meth:`set_cache` at
        ``chart/title/tx`` gives it one). A title added to a chart without one takes the look
        its chart's style part gives; in a stored chart without a style part it has none, as
        Excel writes it. With neither ``text`` nor ``reference`` the title goes, a chart's
        marked deleted. Checked when the package is written: ``KeyError`` for a place without an
        axis, ``ValueError`` for another text in a title typed in several pieces.

        Raises:
            ValueError: Both ``text`` and ``reference``; a place that is neither the chart nor
                an axis; a character XML cannot hold.
        """
        if where != "chart" and not re.fullmatch(
                r"chart/plotArea/(?:cat|val|date|ser)Ax(?:\[\d+\])?", where):  # fmt: skip
            raise ValueError(f"a title is the chart's or an axis's: {where!r}")
        if text is not None and reference is not None:
            raise ValueError("a title holds a text or a reference, not both")
        given = text if text is not None else reference
        if given is not None:
            _xml_text(where, given)
        kind = "text" if text is not None else "reference"
        self._changes().titles[where] = None if given is None else (kind, given)

    def set_group(
        self,
        where: str,
        *,
        grouping: str | None = None,
        gap_width: int | None = None,
        overlap: int | None = None,
        vary_colors: bool | None = None,
        hole_size: int | None = None,
    ) -> None:
        """Set the chart group at ``where``'s grouping, gap width, overlap, varied colors, hole.

        Each element the group holds is given the value, as stored otherwise (``grouping`` as
        the file spells it: ``clustered``, ``stacked``, ``percentStacked``, ``standard``).
        Excel's Insert > Chart writes a stacked column chart with a gap width of 150 and an
        overlap of 100, and its Change Chart Type keeps the gap width a chart has (capture
        ``chart_features``): both are given here, not inferred. A group made ``percentStacked``
        also shows the value axis in percent (its number format ``0%``), as Excel does: a bar
        chart's, and an area chart's as Insert > Chart's 100% Stacked Area makes it (capture
        ``chart_insert_percent``, both platforms). An
        ``overlap`` the group lacks (Insert > Chart's clustered bar has none) goes after its gap
        width, as Excel writes its stacked bar charts. ``vary_colors=True`` colors the one
        series of a bar group by point as Excel does, each point of its values' cache given its
        own color (in a stored chart without a style part, the series' own look goes instead:
        capture ``chart_change``); for another group only the setting is written (its
        points' form is not recorded). ``hole_size`` is a doughnut's hole in percent of its
        size, 10 to 90 as Excel's Format Data Series pane takes it (Insert > Chart's doughnut
        has 75 on Windows, a pie given the doughnut type 50: capture ``chart_kind_changes``).
        Checked when the package is written: ``KeyError`` for another element the group does
        not hold, a hole for a group that is no doughnut.

        Raises:
            ValueError: A hole size outside 10 to 90.
        """
        if hole_size is not None and (
            isinstance(hole_size, bool)
            or not isinstance(hole_size, int)
            or not 10 <= hole_size <= 90
        ):
            raise ValueError(f"a doughnut's hole size is 10 to 90: {hole_size!r}")
        values = {"grouping": grouping, "gap_width": gap_width, "overlap": overlap,
                  "vary_colors": vary_colors, "hole_size": hole_size}  # fmt: skip
        given = {k: (str(int(v)) if isinstance(v, bool) else str(v))
                 for k, v in values.items() if v is not None}  # fmt: skip
        self._changes().groups.setdefault(where, {}).update(given)

    def set_axis(
        self,
        where: str,
        *,
        deleted: bool | None = None,
        min: float | Literal["auto"] | None = None,  # noqa: A002 - as ChartAxis.min and max
        max: float | Literal["auto"] | None = None,  # noqa: A002
        major_unit: float | Literal["auto"] | None = None,
        minor_unit: float | Literal["auto"] | None = None,
        number_format: str | None = None,
        reversed: bool | None = None,  # noqa: A002
        major_gridlines: bool | None = None,
        minor_gridlines: bool | None = None,
        kind: Literal["auto", "text", "date"] | None = None,
        log_base: float | Literal["auto"] | None = None,
        crosses: Literal["auto"] | None = None,
        major_tick_mark: Literal["none", "out", "in", "cross"] | None = None,
    ) -> None:
        """Change the axis at ``where``: removed, its gridlines, kind, bounds, units, order.

        As Excel's Add Chart Element > Axes and Gridlines and the Format Axis pane do (capture
        ``chart_features``, both platforms): ``deleted`` keeps the axis, marked deleted and
        without its line and text properties, and ``deleted=False`` shows it again in a chart
        without a style part, with its major tick marks outside on Windows if it has none (capture
        ``axis_missing``); gridlines are added in Excel's look for its
        default style (a chart's own style part: only those Excel was recorded writing it for),
        or removed; ``kind`` ``text`` makes a category axis a text axis (``auto`` lets Excel
        choose), ``date`` a date axis (``dateAx``, days); ``min``, ``max`` go in its scaling,
        ``major_unit``, ``minor_unit`` after its ``crossBetween``, integers written without a
        decimal point; ``number_format`` is its own, no longer its source's; ``reversed`` orders
        the axis from the maximum, or with ``False`` from the minimum again, the axis crossing
        it moving to the other side; ``log_base`` gives a value axis a logarithmic scale.
        ``"auto"`` takes a bound, a unit or the logarithmic scale back out, for Excel to work
        out; ``crosses="auto"`` leaves where the axis crosses the other unsaid, as Excel's
        Insert > Combo writes its charts; ``major_tick_mark`` sets its major tick marks
        (``none`` on the secondary axes of Insert > Combo, capture ``chart_features``).
        Gridlines added to a stored chart without a style part have no look, as Excel writes
        them (capture ``chart_change``). Checked when the package is written: ``KeyError``
        for a place without an axis, ``ValueError`` for a chart of another style.

        Raises:
            ValueError: A character XML cannot hold.
        """
        if number_format is not None:
            _xml_text(where, number_format)
        if kind not in (None, "auto", "text", "date"):
            raise ValueError(f"an axis's kind is auto, text or date: {kind!r}")
        if major_tick_mark not in (None, "none", "out", "in", "cross"):
            raise ValueError(f"tick marks are none, out, in or cross: {major_tick_mark!r}")
        if crosses not in (None, "auto"):
            raise ValueError(f"where an axis crosses is auto: {crosses!r} is not recorded")
        if log_base is not None and log_base != "auto" and not 2 <= log_base <= 1000:
            raise ValueError(f"a logarithmic scale's base is 2 to 1000: {log_base!r}")
        values = {"deleted": deleted, "major_gridlines": major_gridlines,
                  "minor_gridlines": minor_gridlines, "kind": kind, "min": min, "max": max,
                  "major_unit": major_unit, "minor_unit": minor_unit,
                  "reversed": reversed, "number_format": number_format,
                  "log_base": log_base, "crosses": crosses,
                  "major_tick_mark": major_tick_mark}  # fmt: skip
        self._changes().axes.setdefault(where, {}).update(
            {k: v for k, v in values.items() if v is not None}
        )

    def set_inserted_axis(self, where: str) -> None:
        """Make the category axis at ``where`` the one Insert > Chart builds for its categories.

        From the categories of the chart's first series as the package is written, after every
        other change of the chart (captures ``chart_insert_axis``, ``chart_insert_units``,
        ``chart_insert_gaps``, ``chart_insert_more`` and ``chart_insert_bare``, both platforms): no
        categories, the axis without a number format;
        text, a text axis in ``General``; numbers in a format that shows a date, in a column,
        bar, line, area or stock chart, a date axis (``dateAx``) in their format, its major tick
        marks outside and its base unit days, months or years by the smallest gap between two
        dates (a month from 28 days, a year from 365); other numbers, times of day alone and a
        radar chart's dates, a text axis in their format. A stock chart's date axis over
        anything but dates becomes Excel's text axis, its major tick marks none (capture
        ``chart_insert_bare``). Insert > Chart's own form, which :meth:`set_axis`'s
        ``kind="date"`` (the Format Axis pane's) is not. Checked when the package is written:
        ``KeyError`` for a place without a category or date axis or a chart without series.

        Excel refuses to insert a stock chart over four columns of numbers under a header row,
        whose first it takes as a fourth series rather than as categories: "To create this
        stock chart, arrange the data on your sheet in this order: high price, low price,
        closing price" (capture ``chart_insert_bare``, both platforms). Which cells a chart
        reads is the caller's to decide; this setter builds the axis for the series it holds.
        """
        self._changes().inserted_axes.append(where)

    def set_data_labels(
        self,
        where: str,
        *,
        show_val: bool | None = None,
        show_cat_name: bool | None = None,
        show_ser_name: bool | None = None,
        show_percent: bool | None = None,
        position: str | None = None,
        number_format: str | None = None,
    ) -> None:
        """Show each series' values in data labels in the group at ``where``, or no labels.

        ``show_val=False`` removes them. As Excel's Add Chart Element > Data Labels does for a
        bar or column, line, scatter or pie chart (capture ``chart_features``; the form is Excel
        for Windows'), ``position`` as ``dLblPos`` spells it: ``ctr``, ``inEnd``, ``inBase`` or
        ``outEnd`` for a bar or column chart, ``ctr`` or ``r`` for a line or scatter chart,
        ``ctr`` or ``outEnd`` for a pie chart (its labels with leader lines); for an area, radar
        or stock chart no position, Excel's own place (its Show item; capture
        ``chart_kind_labels``), and a doughnut's labels only removed. Each series gains labels
        in Excel's look for its default style (a chart's own style part: only one Excel was
        recorded writing it for), in a stored chart without a style part without their text's
        look (capture ``chart_change``, Windows), or has the labels it holds moved, their
        position changed alone; the group's own labels take the position. Checked when the
        package is written: ``KeyError`` for a place without a chart group, ``ValueError`` for a
        chart of another style, or labels added to a stored pie chart without a style part.

        Raises:
            ValueError: Labels shown without a position where one is needed, or removed with one,
                another position, a place other than a bar, line, scatter, pie, area, doughnut,
                radar or stock chart group, a doughnut's labels shown, or category or
                series names, percentages or a number format: how Excel writes them is not
                recorded yet.
        """
        unrecorded = {"show_cat_name": show_cat_name, "show_ser_name": show_ser_name,
                      "show_percent": show_percent, "number_format": number_format}  # fmt: skip
        given = [k for k, v in unrecorded.items() if v]
        if given:
            raise ValueError(f"data labels' {', '.join(given)}: how Excel writes it is not "
                             "recorded")  # fmt: skip
        found = re.fullmatch(r"chart/plotArea/(\w+Chart)(?:\[\d+\])?", where)
        positions = _LABEL_POSITIONS.get(found[1] if found else "")
        if positions is None:
            raise ValueError(f"data labels for {where!r}: recorded for a bar, line, scatter, pie, "
                             "area, doughnut, radar or stock chart group only")  # fmt: skip
        shown = show_val if show_val is not None else position is not None
        if shown and position is None and positions == ("",):
            position = ""
        if shown and not positions:
            raise ValueError(f"data labels shown in {where!r}: how Excel shows them is not "
                             "recorded")  # fmt: skip
        if shown and position not in positions:
            raise ValueError(f"a data label position here is {', '.join(positions)}: {position!r}")
        if not shown and position is not None:
            raise ValueError("data labels removed (show_val=False) take no position")
        self._changes().labels[where] = position if shown else None

    def set_series(
        self,
        where: str,
        *,
        marker: str | None = None,
        smooth: bool | None = None,
        line: bool | None = None,
        color: ColorSpec | ChartGradient | Literal["auto"] | None = None,
    ) -> None:
        """Give the series at ``where`` a marker, smoothing, a line or a color.

        As Excel writes the line and scatter charts of its galleries (capture
        ``chart_features``, both platforms): ``marker`` ``circle`` (size 5, in the series'
        color; a line chart's group then shows markers) or ``none``; ``smooth`` and ``line``
        (a 1.5 pt line in the series' color, or none) for a scatter series. In a stored chart
        without a style part a marker added has no color, as Excel writes it
        (capture ``chart_change``).

        ``color`` covers what Excel's automatic color covers for the series, and ``"auto"`` gives
        that back on the same elements. The series of a bar, pie or area chart is filled, its
        outline and effects kept (capture ``chart_format``, both platforms); a
        :class:`ChartGradient` fills it with a gradient (capture ``chart_additions``). Of a line
        or scatter series, its line, where it draws one, and its markers' fill and border, where
        it has them, take the color and keep their width and dashes: a line alone, the markers of a
        scatter chart without lines, or both. Excel takes two commands for these: Shape Outline
        colors the line and the markers' border, Shape Fill the markers' fill; for markers without
        a line, the Format pane's marker Border instead of Shape Outline, which would draw one
        (capture ``chart_series_color``, both platforms). ``"auto"`` writes the color the
        series has by its position, as Excel does in a chart with a style part (for a fill capture
        ``chart_fill_auto``, both platforms); in a stored chart without one, and for a pie's
        series, it takes the fill, the line and the border out, their width and dashes too.

        Checked when the package is written: ``KeyError`` for a place without a series,
        ``ValueError`` for a value not recorded for its chart type.

        Raises:
            ValueError: Another marker, or a color that is not ``RRGGBB`` or a theme color.
        """
        if marker not in (None, "circle", "none"):
            raise ValueError(f"a marker is circle or none: {marker!r} is not recorded")
        fill: object = color
        if isinstance(color, ChartGradient):
            fill = _gradient_fill(color)
        elif color is not None and color != "auto":
            fill = _fill_color(color)
        values = {"marker": marker, "smooth": smooth, "line": line, "color": fill}
        self._changes().looks.setdefault(where, {}).update(
            {k: v for k, v in values.items() if v is not None}
        )

    def add_trendline(
        self,
        series: str,
        type: TrendlineType = "linear",  # noqa: A002 - as ChartTrendline.type
        *,
        order: int | None = None,
        period: int | None = None,
        name: str | None = None,
        forward: float | None = None,
        backward: float | None = None,
        intercept: float | None = None,
        disp_r_sqr: bool | None = None,
        disp_eq: bool | None = None,
    ) -> str:
        """Add a trendline to the series at ``series``, after those it has; its place.

        As Excel's Add Chart Element > Trendline and the Format Trendline pane do (capture
        ``chart_additions``, both platforms): a dotted line in the series' color, without a look in
        a stored chart that has no style part. Written into the part at once, with the changes
        waiting, so the places of the changes made after it read the part as it then is.

        Args:
            series: The series' place (``ChartSeries.where``), in a bar, column, line or scatter
                chart that is not stacked.
            type: ``linear``, ``exp``, ``log``, ``poly``, ``power`` or ``movingAvg``.
            order: A polynomial's order, from 2 (the default) to 6.
            period: A moving average's period, from 2 (the default) to 255.
            name: Its name in the legend; ``None``: Excel's own (``Linear (Sales)``).
            forward: How far it goes on past the data, in periods.
            backward: How far it starts before the data, in periods.
            intercept: Where it crosses the value axis (linear, exponential and polynomial).
            disp_r_sqr: Show R-squared beside it.
            disp_eq: Show its equation beside it. Excel computes both as it draws the chart.

        Raises:
            KeyError: No series at ``series``.
            ValueError: Another chart type or a stacked group; an option the type does not take,
                or one out of Excel's bounds; a chart whose style part's look is not modeled.
        """
        values = {"type": type, "order": order, "period": period, "name": name,
                  "forward": forward, "backward": backward, "intercept": intercept,
                  "disp_r_sqr": disp_r_sqr, "disp_eq": disp_eq}  # fmt: skip
        if name is not None:
            _xml_text("a trendline's name", name)
        data, back, style, bare = self._read_now()
        data, place = _charts.with_trendline(data, self.part, series, values, style, bare=bare)
        self._package._edit.set(self.part, back(data))
        return place

    def set_trendline(
        self,
        where: str,
        *,
        type: TrendlineType | None = None,  # noqa: A002 - as ChartTrendline.type
        order: int | None = None,
        period: int | None = None,
        name: str | None = None,
        forward: float | None = None,
        backward: float | None = None,
        intercept: float | Literal["auto"] | None = None,
        disp_r_sqr: bool | None = None,
        disp_eq: bool | None = None,
    ) -> None:
        """Change the trendline at ``where``, the options as :meth:`add_trendline` takes them.

        ``None`` leaves an option as it is. The name ``"auto"`` and the intercept ``"auto"`` are
        Excel's own again, a forecast of 0 is none. Its look stays; another type keeps what the
        new one takes too, as Excel keeps it (capture ``chart_additions``, ``trend_retyped``).
        Written into the part at once.

        Raises:
            KeyError: No trendline at ``where`` (``ChartTrendline.where``).
            ValueError: As for :meth:`add_trendline`.
        """
        values = {"type": type, "order": order, "period": period, "name": name,
                  "forward": forward, "backward": backward, "intercept": intercept,
                  "disp_r_sqr": disp_r_sqr, "disp_eq": disp_eq}  # fmt: skip
        if name is not None:
            _xml_text("a trendline's name", name)
        data, back, _, bare = self._read_now()
        data = _charts.with_trendline_set(data, self.part, where, values, bare=bare)
        self._package._edit.set(self.part, back(data))

    def remove_trendline(self, where: str) -> None:
        """Remove the trendline at ``where`` (``ChartTrendline.where``).

        Written into the part at once: the series' later trendlines move one place up.

        Raises:
            KeyError: No trendline at ``where``.
        """
        if not _charts.TRENDLINE_PLACE.fullmatch(where):
            raise KeyError(f"{self.part}: no trendline at {where!r}")
        data, back, _, _ = self._read_now()
        self._package._edit.set(self.part, back(_charts.without(data, self.part, where)))

    def set_error_bars(
        self,
        series: str,
        err_val_type: ErrorValueType | None,
        *,
        err_dir: Literal["x", "y"] | None = None,
        err_bar_type: Literal["both", "plus", "minus"] = "both",
        val: float | None = None,
        plus: float | tuple[str, xlio.NumCache | None] | None = None,
        minus: float | tuple[str, xlio.NumCache | None] | None = None,
        no_end_cap: bool = False,
    ) -> None:
        """Give the series at ``series`` error bars in one direction, in place of those it has.

        As Excel's Add Chart Element > Error Bars and the Format Error Bars pane do (capture
        ``chart_additions``, both platforms). Excel's menu gives a scatter series both directions:
        here, two calls. Error bars already in that direction keep their look. Written into the
        part at once.

        Args:
            series: The series' place (``ChartSeries.where``), in a bar, column, line or scatter
                chart.
            err_val_type: What the amount is: ``fixedVal``, ``percentage``, ``stdDev`` (standard
                deviations), ``stdErr`` (the standard error) or ``cust``; ``None`` removes the
                series' error bars in that direction.
            err_dir: ``x`` or ``y``, needed for a scatter series; the others have ``y`` alone,
                written for a line and left out for a bar or column, as Excel does.
            err_bar_type: Which way they go.
            val: The amount: needed for ``fixedVal``, 5 for ``percentage`` and 1 for ``stdDev``
                unless given.
            plus: For ``cust``, the amount upward (or to the right): a number for every point, or
                a range's reference and its cache.
            minus: For ``cust``, the amount downward (or to the left), likewise.
            no_end_cap: Without the caps at their ends.

        Raises:
            KeyError: No series at ``series``.
            ValueError: Another chart type, a direction it does not have or none given for a
                scatter series; an amount its type does not take, lacks or a negative one; a
                chart whose style part's look is not modeled.
        """
        change = _error_bars(err_val_type, err_dir, err_bar_type, val, plus, minus, no_end_cap)
        data, back, style, bare = self._read_now()
        data = _charts.with_error_bars(data, self.part, series, change, style, bare=bare)
        self._package._edit.set(self.part, back(data))

    def _read_now(self) -> tuple[bytes, Callable[[bytes], bytes], bytes | None, bool]:
        """The part, its waiting changes written, and what a change written at once needs.

        What spells it back, its style part, and whether what Excel adds to it has no look.
        """
        self._settle()
        package = self._package
        data, back = _excel_s(package._edit.read(self.part), self.part)
        style = package._chart_style(self.part)
        return data, back, style, style is None and self.part not in package._added_charts

    def add_group(self, type: str, *, bar_dir: str | None = None, secondary: bool = False) -> str:  # noqa: A002 - as ChartGroup.type
        """Add an empty chart group of ``type`` (as the file names it) and return its place.

        As Excel's Change Chart Type > Combo writes a column chart one of whose series it makes
        a line (capture ``chart_features``, Windows; the Mac's object model writes the same but
        keeps the bar group's ``overlap``): a line group after the chart's groups, sharing their
        axes or, with ``secondary``, on new ones (a value axis on the right and a deleted
        category axis); each bar group loses its ``overlap``. Give it series with
        :meth:`move_series`. Written into the part at once, so the places of the changes made
        after it read the part as it then is.

        Raises:
            ValueError: Another type than ``lineChart``, a ``bar_dir``, or a chart that is no bar
                chart: not recorded.
        """
        if type != "lineChart" or bar_dir is not None:
            raise ValueError(f"a {type} group added: recorded for a lineChart only")
        self._settle()
        edit = self._package._edit
        data, back = _excel_s(edit.read(self.part), self.part)
        data, place = _charts.with_line_group(data, self.part, secondary)
        edit.set(self.part, back(data))
        return place

    def move_series(self, where: str, group: str) -> str:
        """Move the series at ``where`` last into the chart group at ``group``; its new place.

        As Excel's Change Chart Type > Combo writes a bar series made a line (capture
        ``chart_features``, Windows): its number, name and data kept, a line in its color, no
        markers. Written into the part at once, as :meth:`add_group`.

        Raises:
            KeyError: No line group at ``group``.
            ValueError: A series other than a bar chart's: not recorded.
        """
        self._settle()
        edit = self._package._edit
        data, back = _excel_s(edit.read(self.part), self.part)
        data, place = _charts.with_series_moved(data, self.part, where, group)
        edit.set(self.part, back(data))
        return place

    def remove_format(self, where: str) -> None:
        """Remove the own formatting of the series at ``where``: its fill, outline and effects.

        As Excel leaves a series given other cells (capture ``chart_format``, both platforms): its
        points' own formatting goes too, and its marker, data labels and trendlines stay. A
        scatter series shown without a line stays so. Written after the edit's other changes of
        the chart but the removals. Checked when the package is written: ``KeyError`` for a place
        without a series.

        Raises:
            ValueError: A place that is not a series'.
        """
        if not re.fullmatch(r"chart/plotArea/\w+Chart(?:\[\d+\])?/ser(?:\[\d+\])?", where):
            raise ValueError(f"{where!r}: a series' formatting is removed, nothing else's")
        self._changes().formats.append(where)

    def remove_series(self, where: str) -> None:
        """Remove the series at ``where`` (``.../barChart/ser[1]``).

        As Delete does on the series selected (capture ``chart_change``): the other series
        keep their ``idx``, and so their automatic colors, and their ``order`` is renumbered from
        0. Written into the part at once, with the changes made before it: the places of the
        changes made after it read the part as it then is.

        Raises:
            KeyError: No series at ``where``.
            ValueError: The only series of its chart group: what Excel leaves is not recorded.
        """
        self._settle()
        edit = self._package._edit
        data, back = _excel_s(edit.read(self.part), self.part)
        edit.set(self.part, back(_charts.without_series(data, self.part, where)))

    def remove_data(self, where: str) -> None:
        """Remove a series' name, categories or x values: its ``tx``, ``cat`` or ``xVal``.

        As Excel writes a chart inserted over a range without names or categories (numbers
        alone, one row or column; capture ``chart_data_rule``, both platforms): the series
        holds no such element. Written last, after the edit's other changes of the chart.
        Checked when the package is written: ``KeyError`` for a place the part does not hold.

        Raises:
            ValueError: A place that is not a series' ``tx``, ``cat`` or ``xVal``.
        """
        if not re.fullmatch(r"chart/plotArea/\w+Chart(?:\[\d+\])?/ser(?:\[\d+\])?/(?:tx|cat|xVal)",
                            where):  # fmt: skip
            raise ValueError(f"{where!r}: a series' tx, cat or xVal is removed, nothing else")
        self._changes().removals.append(where)

    def set_pivot_source(self, name: str) -> None:
        """Set the name a pivot chart's ``c:pivotSource`` gives its pivot table.

        ``name`` as Excel writes it, the file's name in brackets, the sheet and the table
        (``[book.xlsx]Pivot!PivotTable1``); the rest of the part is kept. Checked when the
        package is written: ``KeyError`` for a chart that is no pivot chart.

        Raises:
            ValueError: A character XML cannot hold.
        """
        _xml_text("pivotSource", name)
        self._changes().pivot_source = name

    def _settle(self) -> None:
        """Write the changes waiting, so that the places in the part are those they named."""
        waiting = self._package._chart_changes.pop(self.part, None)
        if waiting is not None:
            followed, waiting.followed = waiting.followed, None
            self._package._write_chart(self._package._edit, self.part, waiting)
            if followed is not None:  # told from the table as stored: written with the package
                self._changes().followed = followed

    def _changes(self) -> _ChartChanges:
        return self._package._chart_changes.setdefault(self.part, _ChartChanges())


TrendlineType = Literal["linear", "exp", "log", "poly", "power", "movingAvg"]
"""A trendline's type, as the file names it."""
ErrorValueType = Literal["fixedVal", "percentage", "stdDev", "stdErr", "cust"]
"""What the amount of error bars is, as the file names it."""


def _error_bars(
    kind: str | None,
    way: str | None,
    bars: str,
    val: float | None,
    plus: float | tuple[str, xlio.NumCache | None] | None,
    minus: float | tuple[str, xlio.NumCache | None] | None,
    no_end_cap: bool,
) -> _charts.ErrorBarsChange:
    """:meth:`Chart.set_error_bars`' arguments, checked."""
    if way not in (None, "x", "y") or bars not in ("both", "plus", "minus"):
        raise ValueError(f"error bars along {way!r}, {bars!r}: x or y, and both, plus or minus")
    if kind is not None and kind not in get_args(ErrorValueType):
        raise ValueError(f"error bars of {kind!r}: one of {', '.join(get_args(ErrorValueType))}")
    custom = {"plus": plus, "minus": minus}
    if kind != "cust" and (plus is not None or minus is not None):
        raise ValueError("plus and minus amounts are for error bars of cust")
    if kind == "cust":
        lacking = [k for k, v in custom.items() if v is None and bars in ("both", k)]
        if lacking:
            raise ValueError(f"custom error bars without their {' and '.join(lacking)}")
    if val is not None and kind in (None, "stdErr", "cust"):
        raise ValueError(f"an amount for error bars of {kind}, which take none")
    if val is None:
        if kind == "fixedVal":
            raise ValueError("error bars of a fixed value without val")
        val = {"percentage": 5.0, "stdDev": 1.0}.get(kind or "")
    for amount in (val, plus, minus):
        if isinstance(amount, (int, float)) and not 0 <= amount < float("inf"):
            raise ValueError(f"error bars of {amount!r}: an amount is not negative")

    def data(
        amount: float | tuple[str, xlio.NumCache | None] | None,
    ) -> _charts.DataChange | None:
        if amount is None:
            return None
        if isinstance(amount, tuple):
            reference, cache = amount
            _xml_text("an error amount", reference)
            if cache is not None:
                _charts.checked(cache)
                _cache_text("an error amount", cache)
            return _charts.DataChange("numRef", reference, cache)
        point = xlio.CachePoint(0, _charts._number(amount).decode())
        return _charts.DataChange("numLit", cache=xlio.NumCache("General", 1, (point,)))

    return _charts.ErrorBarsChange(kind, way, bars, val, data(plus), data(minus), no_end_cap)


_SCHEME = ("bg1", "tx1", "bg2", "tx2", "accent1", "accent2", "accent3", "accent4", "accent5",
           "accent6", "hlink", "folHlink")  # fmt: skip


def _fill_color(color: ColorSpec) -> bytes:
    """A color as DrawingML writes it."""
    if isinstance(color, str):
        text = color.lstrip("#").upper()
        if not re.fullmatch(r"(?:[0-9A-F]{2})?[0-9A-F]{6}", text):
            raise ValueError(f"not a color RRGGBB: {color!r}")
        return b'<a:srgbClr val="%s"/>' % text[-6:].encode()
    if color.rgb is not None:
        return _fill_color(color.rgb)
    if color.theme is not None and not color.tint and color.theme < len(_SCHEME):
        return b'<a:schemeClr val="%s"/>' % _SCHEME[color.theme].encode()
    raise ValueError(f"a fill color is RRGGBB or a theme color without a tint: {color!r}")


_UNCHANGED = object()
# each chart group's data label positions Excel was recorded writing (capture chart_features)
_LABEL_POSITIONS = {
    "barChart": ("ctr", "inEnd", "inBase", "outEnd"),
    "lineChart": ("ctr", "r"),
    "scatterChart": ("ctr", "r"),
    "pieChart": ("ctr", "outEnd"),
    # Show alone, at Excel's own place (capture chart_kind_labels); a doughnut's labels can be
    # removed, but how Excel shows them is not recorded
    **dict.fromkeys(("areaChart", "radarChart", "stockChart"), ("",)),
    "doughnutChart": (),
}


def _excel_s(data: bytes, part: str) -> tuple[bytes, Callable[[bytes], bytes]]:
    """A chart part spelled as Excel spells it, and what spells it back as its program did.

    The chart writers search and write Excel's spelling; openpyxl's, say, has no ``c:``.
    """
    prefixes = {"c": _charts.C, "a": ns.DRAWING_MAIN}
    if _charts.C.encode() not in data[:4096] or as_excel_spells(data, prefixes):
        return data, lambda changed: changed
    spelled = Respelled(data, part, prefixes)
    return spelled.data, spelled.back


class _Followed(NamedTuple):
    """Where a pivot chart's table is after an edit renamed or moved it."""

    name: str
    sheet: str
    """The sheet it was on."""
    to: str
    """The sheet it is on."""
    whole: Box
    """The cells it stood on, its page fields' with them."""
    rows: int
    columns: int


@dataclasses.dataclass
class _ChartChanges:
    """A chart part's changes waiting to be written."""

    references: dict[str, str] = dataclasses.field(default_factory=dict)
    caches: dict[str, Any] = dataclasses.field(default_factory=dict)
    contents: dict[str, Any] = dataclasses.field(default_factory=dict)
    extensions: dict[tuple[str, str], Any] = dataclasses.field(default_factory=dict)
    unlink: bool = False  # a pivot chart whose table goes: made a plain chart when written
    series: list[str] = dataclasses.field(default_factory=list)  # groups given a series, in turn
    legend: Any = _UNCHANGED  # a legend position, None for none, or left as it is
    # a chart's or axis's place: ("text" or "reference", its text), or None for no title
    titles: dict[str, tuple[str, str] | None] = dataclasses.field(default_factory=dict)
    groups: dict[str, dict[str, str]] = dataclasses.field(default_factory=dict)
    axes: dict[str, dict[str, Any]] = dataclasses.field(default_factory=dict)
    labels: dict[str, str | None] = dataclasses.field(default_factory=dict)  # group: position
    looks: dict[str, dict[str, Any]] = dataclasses.field(default_factory=dict)  # series
    removals: list[str] = dataclasses.field(default_factory=list)  # series' tx, cat, xVal
    formats: list[str] = dataclasses.field(default_factory=list)  # series whose look goes
    pivot_source: str | None = None  # c:pivotSource's name
    # the formats a copy of a chart of its pivot table adds, by number
    pivot_formats: list[dict[int, int]] = dataclasses.field(default_factory=list)
    followed: _Followed | None = None  # its pivot table renamed or moved
    inserted_axes: list[str] = dataclasses.field(default_factory=list)  # built from categories


def _xml_text(where: str, text: str) -> None:
    if _XML_ILLEGAL.search(text):
        raise ValueError(f"{where}: a character XML cannot hold")


def _cache_text(where: str, cache: Any) -> None:
    levels = cache.levels if isinstance(cache, xlio.MultiLevelStrCache) else (cache.points,)
    for point in (p for level in levels for p in level):
        _xml_text(where, point.text)
        if point.format_code is not None:
            _xml_text(where, point.format_code)
    if getattr(cache, "format_code", None) is not None:
        _xml_text(where, cache.format_code)


class Package:
    """A workbook's package as an edit changes it (from :func:`open`).

    Parts are named as the package stores them (``xl/worksheets/sheet1.xml``, no leading
    ``/``). Part changes (:meth:`set`, :meth:`add`, :meth:`remove`, :meth:`relate`) take effect
    at once; the sheets' cell changes and the styles are applied when the package is read back
    (:meth:`workbook`, :meth:`save_to`) or saved, after every part change.
    """

    def __init__(
        self,
        source: str | os.PathLike[str] | BinaryIO,
        limits: ReadLimits | None,
        *,
        platform: Platform = "windows",
        builtin_formats: Mapping[int, str] | None = None,
    ) -> None:
        self._builtin_formats = _currency_codes(builtin_formats)
        self._source = source
        self._limits = limits
        self._book = Book(source, limits)
        self._edit = PackageEdit(self._book.package)
        self._sheets: dict[str, Sheet] = {}
        self._styles: Styles | None = None
        self._styles_part: str | None = None
        # A calculated column's dxf, added to the styles once: (table, column, format) -> index.
        self._calculated_dxfs: dict[tuple[str, str, str], int] = {}
        self._book_edit: BookEdit | None = None
        self._workbook_set = False
        self._cache_edits: list[tuple[Any, Any]] = []
        self._reading: xlio.Workbook | None = None
        self._shapes: dict[str, tuple[object, _pivot_select.Shape | None]] = {}
        self._rules_made = 0
        # The last write into an empty BytesIO, while no edit has been made since and if it drew
        # no random or clock value: (its key, its bytes), given again for the same key.
        self._last_write: tuple[tuple[object, ...], bytes] | None = None
        self._stored_digests: dict[str, str | None] = {}  # a cache part -> its stored source's
        # (sheet, range) -> the stored cells there holding a value or a formula
        self._stored_held: dict[tuple[str, str], tuple[tuple[int, int], ...]] = {}
        # a pivot chart's copy: the stored chart it is of
        self._chart_copies: dict[str, str] = {}
        # a pivot table's part: its chart copied, the copy's number and its formats'
        self._chart_formats: dict[str, list[tuple[int, int, dict[int, int]]]] = {}
        self._chart_changes: dict[str, _ChartChanges] = {}  # a chart part's changes waiting
        self._added_charts: set[str] = set()  # the charts this edit added
        self.platform: Platform = platform
        """The platform whose rules the edit follows (``"windows"`` or ``"mac"``)."""

    # The workbook --------------------------------------------------------------------------

    @property
    def workbook_part(self) -> str:
        """The workbook part (``xl/workbook.xml``)."""
        return self._book.workbook_part

    @property
    def date1904(self) -> bool:
        """Whether dates count from 1904 (``workbookPr date1904``).

        Where the file leaves it out they count from 1900, as Excel reads it. A workbook part
        given by :meth:`set` is read as given.
        """
        if not self._workbook_set:
            return self._book.date1904
        root = xml.etree.ElementTree.fromstring(self._edit.read(self.workbook_part))
        held = next((e for e in root if local(e.tag) == "workbookPr"), None)
        return held is not None and flag(held.get("date1904"), False)

    @property
    def book(self) -> Workbook:
        """The workbook's sheets and names, to add, move, hide and select sheets and set names."""
        return Workbook(self)

    def _books(self) -> BookEdit:
        if self._book_edit is None:
            self._book_edit = BookEdit(self._book, self._edit, self.platform)
        return self._book_edit

    def _sheet_list(self) -> list[tuple[str, str, str]]:
        if self._book_edit is not None or self._workbook_set:
            return self._books().sheets()
        return [(s.name, s.part, s.kind) for s in self._book.sheets]

    @property
    def sheet_names(self) -> list[str]:
        """The sheets that hold cells (worksheets and macro sheets), in the workbook's order.

        Sheets added or moved through :attr:`book` are listed where they now are.
        """
        return [name for name, _, kind in self._sheet_list()
                if kind in ("worksheet", "xlMacrosheet", "xlIntlMacrosheet")]  # fmt: skip

    def sheet(self, name: str) -> Sheet:
        """The sheet named ``name``, to change its cells (one added through :attr:`book` too).

        Raises:
            KeyError: The workbook has no such sheet holding cells.
        """
        if name not in self._sheets:
            part = next((p for n, p, kind in self._sheet_list() if n == name
                         and kind in ("worksheet", "xlMacrosheet", "xlIntlMacrosheet")),
                        None)  # fmt: skip
            if part is None:
                raise KeyError(f"no sheet holding cells named {name!r}")
            sheet = Sheet(name, part)
            sheet._book = self._books
            sheet._table_name = self._table_name
            sheet._default_style = self._default_table_style
            sheet._drawing_ids = lambda: self._highest_drawing_id(name)
            sheet._stored_tables = lambda: self._tables_of(name)
            sheet._find_table = self._find_table
            sheet._sheet_part = self._cells_part
            sheet._find_pivot = self._pivot_step
            sheet._package = self
            sheet._pivot_room = self._pivot_room
            sheet._edit_platform = self.platform
            sheet._styles = lambda: self.styles
            sheet._stored_cells = self._stored_cells
            self._sheets[name] = sheet
        return self._sheets[name]

    def _add_chart_parts(
        self, chart: bytes, style: bytes | None, colors: bytes | None
    ) -> tuple[str, dict[str, str | None]]:
        """A chart part added, its style and colors parts related from it; their names."""
        if _root_of(chart, "chart") != f"{{{_CHART_NS}}}chartSpace":
            raise ValueError("chart: not a chart part (c:chartSpace)")
        given = {"style": style, "colors": colors}
        for what, data in given.items():
            root = _CHART_PARTS[what][3]
            if data is not None and _root_of(data, what) != f"{{{_STYLE_NS}}}{root}":
                raise ValueError(f"{what}: not a chart's {what} part (cs:{root})")
        edit = self._edit
        part = edit.free_name("xl/charts/chart{}.xml")
        number = part.removeprefix("xl/charts/chart").removesuffix(".xml")
        edit.add(part, bytes(chart), _CHART_TYPE)
        made: dict[str, str | None] = {}
        for what, data in given.items():
            if data is None:
                made[what] = None
                continue
            stem, content_type, relationship, _ = _CHART_PARTS[what]
            own = f"xl/charts/{stem}{number}.xml"
            target = own if not edit.exists(own) else edit.free_name(f"xl/charts/{stem}{{}}.xml")
            edit.add(target, bytes(data), content_type)
            edit.relate(part, target, relationship)
            made[what] = target
        self._added_charts.add(part)
        return part, made

    def add_chart_sheet(
        self,
        chart: bytes,
        *,
        name: str,
        before: str | None = None,
        after: str | None = None,
        style: bytes | None = None,
        colors: bytes | None = None,
    ) -> AddedChart:
        """Add a chart sheet showing a chart, from its part's bytes; returns its parts and frame.

        Written as Excel writes a chart its Move Chart dialog moves to a new sheet (capture
        ``chart_features``, case ``chart_sheet``, both platforms): the chart sheet's part, its
        chart fitted to the window (``zoomToFit``), Excel's page margins, and a drawing of one
        frame, locked from grouping, related to the chart, whose own parts are added as
        :meth:`Sheet.add_chart` adds them. The sheet goes before the active one unless ``before``
        or ``after`` names another, and is neither active nor selected, as a sheet
        :meth:`Workbook.create_sheet` adds (Excel makes it active:
        :meth:`Workbook.set_active_sheet` does). The frame's size is the one recorded on the
        edit's platform, which Excel works out from its own window and printer, as it does the
        zoom, which is left out.

        Args:
            chart: The chart part's XML (``c:chartSpace``), written as given.
            name: The sheet's name.
            before: The sheet it goes before, or
            after: the sheet it goes after.
            style: The chart's style part's XML (``cs:chartStyle``), or ``None`` for none.
            colors: The chart's colors part's XML (``cs:colorStyle``), or ``None`` for none.

        Raises:
            KeyError: No sheet is named ``before`` or ``after``.
            ValueError: A name Excel refuses (:meth:`Workbook.create_sheet`), both ``before``
                and ``after``, or a part that is not XML or not of its kind.
        """
        if before is not None and after is not None:
            raise ValueError("a chart sheet goes before a sheet or after one, not both")
        books = self._books()
        model = books.model
        _check_sheet_name(name, [s.name for s in model.sheets])
        beside = before if before is not None else after
        if beside is not None:
            at = model.sheets.index(model.find(beside)) + (after is not None)
        else:
            at = model.sheets.index(model.active) if model.active is not None else 0
        part, made = self._add_chart_parts(chart, style, colors)
        edit = self._edit
        drawing = edit.free_name("xl/drawings/drawing{}.xml")
        box = DrawingBox(Anchor("absolute", pos=(0, 0), ext=_CHART_SHEET[self.platform]),
                         0, 0, 0, 0)  # fmt: skip
        frame = ChartStep(box, 2, "Chart 1", None, part)
        edit.add(drawing, chart_sheet_drawing(frame, "rId1"), DRAWING_TYPE)
        edit.relate(drawing, part, CHART)
        books.apply(AddChartSheet(name, at, drawing))
        return AddedChart(part, frame.id, frame.name, made["style"], made["colors"])

    def _reads_by_excel_2007(self) -> bool:
        if self._reading is None:
            self._reading = xlio.Workbook(self._book)
        return self._reading._by_excel_2007

    def _pivot_chart(self, part: str) -> tuple[str, xlio.PivotTable] | None:
        """The stored sheet and pivot table the chart ``part`` shows; ``None``: a plain chart.

        Raises:
            ValueError: The workbook holds no such table.
        """
        if self._reading is None:
            self._reading = xlio.Workbook(self._book)
        chart = _charts.read_chart(self._edit.read(part), part, 1 << 62)
        if chart.pivot_source is None:
            return None
        sheet, _, name = chart.pivot_source.rpartition("]")[2].rpartition("!")
        for found in self._reading.sheets:
            if found.kind == "worksheet" and _is_sheet(sheet, found.name):
                for table in found.pivot_tables:
                    if table.name.casefold() == name.casefold():
                        return found.name, table
        raise ValueError(f"{part} shows a pivot table the workbook does not hold: {name!r}")

    def _shown_by(self, sheet: str, name: str) -> list[str]:
        """The parts of the charts that show a stored pivot table, this edit's copies too."""
        assert self._reading is not None
        stored = _pivot_charts(self._reading, sheet, name)
        return [*stored, *(made for made, source in self._chart_copies.items() if source in stored)]

    def _copy_pivot_chart(
        self, part: str, made: str, sheet: str, table: xlio.PivotTable, *, cut: bool
    ) -> None:
        """Make ``made``, a copy of the pivot chart ``part``, a chart of its table ``table``.

        As Excel copies one (capture ``pivot_chart_moved``): the table's next number, its formats
        in the table under new numbers for both, and in each chart of the table; there their
        markers alone, though Excel sometimes adds a label marked deleted (``QUIRKS.md``).
        """
        from xlio import _pivot_change

        source = self._chart_copies.get(part, part)
        reading = self._reading
        assert reading is not None
        stored = reading.parts.read(table.part)
        pending = self._chart_formats.setdefault(table.part, [])
        for done in pending:
            stored = _pivot_change.with_chart_copied(stored, *done)
        number, held = _pivot_change.chart_format_ids(stored)
        charts = self._shown_by(sheet, table.name)
        numbers, formats = [number - 1], [f for fs in held.values() for f in fs]
        own = 0
        for chart in {*charts, part, made}:
            data, _ = _excel_s(self._edit.read(chart), chart)
            k, found = _charts.pivot_format_ids(data, chart)
            numbers.append(k)
            formats += found
            own = k if chart == part else own
        number = max(numbers) + 1
        first = max(formats, default=0) + 1
        added = {f: first + k for k, f in enumerate(sorted(set(held.get(own, ()))))}
        pending.append((own, number, added))
        data, back = _excel_s(self._edit.read(made), made)
        self._edit.set(made, back(_charts.as_pivot_copy(data, made, number, added)))
        for chart in charts:
            if added and not (cut and chart == part):
                change = self._chart_changes.setdefault(chart, _ChartChanges())
                change.pivot_formats.append(added)
        self._chart_copies[made] = source
        waiting = self._chart_changes.get(part)
        if waiting is not None and waiting.followed is not None:
            change = self._chart_changes.setdefault(made, _ChartChanges())
            change.followed = waiting.followed

    def _pivot_step(self, sheet: str, name: str, shared: bool = False) -> _PivotStep:
        """The stored pivot table ``name`` on ``sheet`` and its parts.

        ``shared``: its cache may serve other tables (listed in ``sharing``).
        """
        if self._reading is None:
            self._reading = xlio.Workbook(self._book)
        reading = self._reading
        for table in reading[sheet].pivot_tables:
            if table.name.casefold() == name.casefold():
                cache = table.cache.part
                records = next(
                    (r.target_part for r in reading.parts.relationships(cache)
                     if r.type.endswith("/pivotCacheRecords") and r.target_part is not None),
                    None,
                )  # fmt: skip
                sharing = [
                    (s.name, t.name) for s in reading.sheets if s.kind == "worksheet"
                    for t in s.pivot_tables if t.cache.part == cache and t.part != table.part
                ]  # fmt: skip
                if sharing and not shared:
                    other = sharing[0][1]
                    raise ValueError(f"pivot table {name!r} shares its cache with {other!r}: "
                                     "refresh_pivots refreshes them together")  # fmt: skip
                source = next((s for s in reading.parts.xml(cache).iter()
                               if s.tag.endswith("}worksheetSource")), None)  # fmt: skip
                if source is not None and f"{{{_REL}}}id" in source.attrib:
                    raise ValueError("a pivot table whose source is a range of another workbook")
                slicers, timelines = _caches_of(reading, table.cache)
                for part, root in ((table.part, b"pivotTableDefinition"),
                                   (cache, b"pivotCacheDefinition"),
                                   (records, b"pivotCacheRecords")):  # fmt: skip
                    data = None if part is None else unprefixed(reading.parts.read(part))
                    if data is not None and not re.search(rb"<%s\b" % root, data[:4096]):
                        raise ValueError(f"the part {part} is spelled with another default "
                                         "namespace, as no program is known to write it"
                                         )  # fmt: skip
                options = _layout_options(reading.parts.xml(table.part), table)
                formats: tuple[Any, ...] = ()
                if table.formats or any(u.path.startswith("formats/") for u in table.unparsed):
                    from xlio._pivot_formats import read_formats

                    formats = read_formats(reading.parts.xml(table.part))
                limit = reading.parts.xml(cache).get("missingItemsLimit")
                drops = limit is not None and int(limit) == 0
                conditions = _pivot_conditions.read_conditions(reading.parts.xml(table.part))
                numbers = {c.priority for c in conditions}
                table_data = reading.parts.read(table.part)
                mine = next((s for s in self._sheets.values() if s.part == reading[sheet].part),
                            None)  # fmt: skip
                changes = mine._early.get(table.part) if mine is not None else None
                if changes:  # its rules this edit made or cleared, as if it were stored with them
                    areas = _pivot_rules.areas_of(changes)
                    table_data = _pivot_moves.with_rules(unprefixed(table_data), areas)
                    conditions = _pivot_conditions.read_conditions(
                        xml.etree.ElementTree.fromstring(table_data)
                    )
                    numbers |= set(changes)
                return _PivotStep(table, table.part, cache, records, reading.date1904,
                                  sharing=tuple(sharing), formats=formats,
                                  conditions=conditions,
                                  ruled=dict.fromkeys(numbers), rebuilt_table=bool(changes),
                                  drops_missing=drops, options=options,
                                  merges=_merges_inside(reading[sheet].merges, table),
                                  table_data=table_data,
                                  cache_data=reading.parts.read(cache),
                                  sheet=reading[sheet].name, workbook=self.workbook_part,
                                  slicers=slicers, timelines=timelines,
                                  views=(*slicers, *timelines),
                                  driven=_slicer_write.driven_fields(
                                      reading[sheet].name, table, (*slicers, *timelines)),
                                  sheet_ids=_sheet_ids(reading))  # fmt: skip
        raise KeyError(f"no pivot table named {name!r} on sheet {sheet!r}")

    def _joined(self, sheet: str, name: str) -> _Joined:
        """The pivot cache of a table, stored or added in this edit."""
        for mine in self._sheets.values():
            for a in mine._pivot_adds if mine.name.casefold() == sheet.casefold() else ():
                if a.name.casefold() == name.casefold():
                    return self._joined_of(a)
        step = self._pivot_step(sheet, name, True)
        for other in self._sheets.values():
            if any(p.cache == step.cache for p in other._pivot_steps):
                raise ValueError(f"the pivot cache of {name!r} is changed already: save the "
                                 "package first")  # fmt: skip
        return _Joined(step.table.cache, step.cache, None)

    def _joined_of(self, a: _PivotAdd) -> _Joined:
        """The cache of a table added before, its own or the one it joined."""
        table = a.table
        names = [f.name for f in table.cache.fields if f.database_field]
        columns = [list(a.refresh.source[n]) for n in names]
        fields = tuple(
            dataclasses.replace(f, items=tuple(a.refresh.shared_items.get(f.name, ())),
                                group=a.refresh.groups.get(f.name, f.group))
            for f in table.cache.fields)  # fmt: skip
        cache = dataclasses.replace(
            table.cache, fields=fields, _calculated=tuple(a.refresh.calculated_items),
            _records=lambda: iter(list(zip(*columns, strict=True))),
        )  # fmt: skip
        own = a.joins is None and a.joins_added is None
        return _Joined(cache, a.joins, a if own else a.joins_added)

    def _pivot_source(self, source: str) -> tuple[str, str | None, Box]:
        """Where a new pivot table reads: its ``worksheetSource``'s attributes, sheet and range.

        The sheet ``None`` for a table, every row of which is a record.

        A table's name or a workbook's defined name is written by name, as Excel keeps it
        (capture ``pivot_source``), those this edit makes among them.
        """
        from xlio._clear import parse_box
        from xlio._print import _sheet_and_range

        sheet, ref = _sheet_and_range(source)
        box = parse_box(ref) or _pivot_stale.whole_columns(ref) if sheet else None
        if sheet is None:
            if self._reading is None:
                self._reading = xlio.Workbook(self._book)
            name, sheet, box = self._named_source(self._reading, source)
            written = f'name="{_esc(name)}"'
        else:
            written = "" if box is None else f'ref="{ref_of(box)}" sheet="{_esc(sheet)}"'
            if box is not None and box[0] < box[2]:
                self._cells_part(sheet)
        if box is None or box[0] == box[2]:
            raise ValueError(f"not a sheet's range with its header row: {source!r}")
        return written, sheet, box

    def _named_source(
        self, reading: xlio.Workbook, name: str
    ) -> tuple[str, str | None, Box | None]:
        """The range of the table or the defined name ``name``, with the name as it is written.

        And the sheet of a defined name's range.
        """
        from xlio._clear import parse_box
        from xlio._print import _sheet_and_range

        tables = [
            (t.display_name, parse_box(t.ref), t.header_row_count > 0, t.totals_row_count)
            for s in reading.sheets if s.kind == "worksheet" for t in s.tables
        ]  # fmt: skip
        tables += [(t.name or "", t.box, t.header, int(t.totals))
                   for s in self._sheets.values() for t in s._tables]  # fmt: skip
        for found, box, header, totals in tables:
            if found.casefold() == name.casefold() and box is not None:
                if not header:
                    raise ValueError(f"a pivot table of table {found!r}, which has no header row")
                return found, None, (box[0], box[1], box[2] - totals, box[3])
        if self._book_edit is not None:
            named = [(n.name, xml.sax.saxutils.unescape(n.text), n.sheet is None)
                     for n in self._book_edit.model.names]  # fmt: skip
        else:
            named = [(n.name, n.text, n.sheet is None) for n in reading.defined_names]
        here = [(n, text) for n, text, everywhere in named
                if everywhere and n.casefold() == name.casefold()]  # fmt: skip
        if not here:
            local = any(n.casefold() == name.casefold() for n, _, _ in named)
            raise ValueError("no range with a sheet, table or defined name of the workbook: "
                             f"{name!r}"
                             + (" (a name of one sheet)" if local else ""))  # fmt: skip
        sheet, ref = _sheet_and_range(here[0][1].strip())
        box = parse_box(ref) or _pivot_stale.whole_columns(ref) if sheet else None
        if box is None or sheet not in self.sheet_names:
            raise ValueError(f"a pivot table of the name {here[0][0]!r}, which is not one range of "
                             "the workbook")  # fmt: skip
        return here[0][0], sheet, box

    def _pivot_room(self, sheet: str) -> _PivotRoom:
        """What a new pivot table on ``sheet`` keeps clear of, and the workbook's date system."""
        from xlio._clear import parse_box

        if self._reading is None:
            self._reading = xlio.Workbook(self._book)
        reading = self._reading
        book: set[str] = set()
        here: set[str] = set()
        boxes: list[Box] = []
        for s in reading.sheets:
            if s.kind != "worksheet":
                continue
            for t in s.pivot_tables:
                book.add(t.name.casefold())
                if s.name == sheet:
                    here.add(t.name.casefold())
                    if (b := parse_box(t.location.ref)) is not None:
                        boxes.append(b)
        for other in self._sheets.values():
            book |= {a.name.casefold() for a in other._pivot_adds}
        mine = self._sheets.get(sheet)
        if mine is not None:
            here |= {a.name.casefold() for a in mine._pivot_adds}
        stored = reading[sheet]
        boxes += [b for t in stored.tables if (b := parse_box(t.ref)) is not None]
        boxes += [b for m in stored.merges if (b := parse_box(m)) is not None]
        return _PivotRoom(book, here, boxes, reading.date1904)

    def _stored_cells(self, sheet: str, ref: str) -> list[tuple[int, int]]:
        """The stored cells of ``ref`` on ``sheet`` holding a value or a formula."""
        found = self._stored_held.get((sheet, ref))
        if found is None:
            if self._reading is None:
                self._reading = xlio.Workbook(self._book)
            found = self._stored_held[sheet, ref] = tuple(
                (c.row, c.column)
                for c in self._reading[sheet].cells(ref)
                if c.value is not None or c.formula is not None
            )
        return list(found)

    def _stored_reading(self, stored: Book) -> xlio.Workbook:
        """The package as stored, read.

        The one reading kept for it (``stored`` never changes), or a new one for another package
        written along the way.
        """
        if stored is not self._book:
            return xlio.Workbook(stored)
        if self._reading is None:
            self._reading = xlio.Workbook(self._book)
        return self._reading

    def _cells_part(self, name: str) -> str:
        """The part of the sheet holding cells named ``name``."""
        kinds = ("worksheet", "xlMacrosheet", "xlIntlMacrosheet")
        part = next((p for n, p, kind in self._sheet_list() if n == name and kind in kinds), None)
        if part is None:
            raise KeyError(f"no sheet holding cells named {name!r}")
        return part

    def _find_table(self, sheet: str, table: str) -> tuple[str, str, tuple[int, int, int, int]]:
        """The stored table's part, name and range."""
        from xlio._clear import parse_box

        if self._reading is None:
            self._reading = xlio.Workbook(self._book)
        if sheet not in [s.name for s in self._reading.sheets]:
            raise KeyError(f"no sheet named {sheet!r}")
        for t in self._reading[sheet].tables:
            if t.display_name.casefold() == table.casefold() and t.part:
                box = parse_box(t.ref)
                if box is not None:
                    return t.part, t.display_name, box
        raise KeyError(f"no table named {table!r} on sheet {sheet!r}")

    def _taken(self, reading: xlio.Workbook, edit: PackageEdit) -> tuple[_Names, list[int]]:
        """The table and defined names in use (case folded), and the tables' ids."""
        names = None
        if self._book_edit is not None:  # the defined names as the edit has them
            names = [n.name for n in self._book_edit.model.names]
        return taken_names(reading, edit, names)

    def _tables_of(self, name: str) -> dict[str, tuple[str, list[str]]]:
        """The stored sheet's tables: name folded -> (name, its columns' names)."""
        if self._reading is None:
            self._reading = xlio.Workbook(self._book)
        if name not in [s.name for s in self._reading.sheets]:
            return {}
        return {
            t.display_name.casefold(): (t.display_name, [c.name for c in t.columns])
            for t in self._reading[name].tables
        }

    def _driver_names(self) -> tuple[set[str], set[str]]:
        """The names a new slicer's or timeline's cache, and its view, must not take."""
        if self._reading is None:
            self._reading = xlio.Workbook(self._book)
        reading = self._reading
        caches = {n.name.casefold() for n in reading.defined_names}
        caches |= {c.name.casefold() for c in reading.slicer_caches}
        caches |= {c.name.casefold() for c in reading.timeline_caches}
        views: set[str] = set()
        for sheet in reading.sheets:
            if sheet.kind == "worksheet":
                views |= {v.name.casefold() for v in sheet.slicers}
                views |= {t.name.casefold() for t in sheet.timelines}
        for s in self._sheets.values():
            added = [v for v in s._views if isinstance(v, _slicer_parts.AddView)]
            caches |= {a.cache.name.casefold() for a in added}
            views |= {a.view.name.casefold() for a in added}
            views |= {v.after.name.casefold() for v in s._views
                      if isinstance(v, _slicer_parts.SetView)}  # fmt: skip
        return caches, views

    def _highest_drawing_id(self, name: str) -> int:
        """The highest object id in the stored sheet's drawing (0 without one)."""
        if self._reading is None:
            self._reading = xlio.Workbook(self._book)
        if name not in [s.name for s in self._reading.sheets]:
            return 0
        drawing = self._reading[name].drawing
        if drawing is None:
            return 0

        def ids(objects: Sequence[xlio.DrawingObject]) -> list[int]:
            out = []
            for o in objects:
                if o.id is not None:
                    out.append(o.id)
                out += ids(o.children)
            return out

        # a slicer's or a timeline's shape is among markup alternatives the reader leaves out
        text = self._reading.parts.read(drawing.part)
        written = [int(n) for n in re.findall(rb'<[\w.-]*:?cNvPr\b[^>]*?\sid="(\d{1,9})"', text)]
        return max([*ids(drawing.objects), *written], default=0)

    def _default_table_style(self) -> str | None:
        """The workbook's default table style (``tableStyles defaultTableStyle``), or ``None``."""
        if self._reading is None:
            self._reading = xlio.Workbook(self._book)
        return self._reading.styles.table_styles.default_table_style

    def _table_name(self, name: str | None) -> str:
        if self._reading is None:
            self._reading = xlio.Workbook(self._book)
        taken, _ = self._taken(self._reading, self._edit)
        taken |= {t.name.casefold() for s in self._sheets.values() for t in s._tables if t.name}
        taken |= {c.name.casefold() for s in self._sheets.values() for c in s._table_copies}
        if name is None:
            return free_name(taken)
        check_name(name)
        if name.casefold() in taken:
            raise ValueError(f"the workbook holds a name or table {name!r}")
        return name

    @property
    def styles(self) -> Styles:
        """The workbook's cell formats, to make or find the formats cells take.

        Raises:
            KeyError: The workbook has no styles part.
        """
        if self._styles is None:
            rels = self._edit.relationships(self.workbook_part)
            part = next((t for _, typ, t, ext in rels if typ.endswith("/styles") and not ext), None)
            if part is None:
                raise KeyError("the workbook has no styles part")
            self._styles_part = part
            self._styles = Styles(
                self._edit.read(part), self.platform, self._theme_fonts,
                self._builtin_formats, self._number_format_moved,
            )  # fmt: skip
            _changed()  # from now on the styles part is written from it (deflated)
        return self._styles

    def _number_format_moved(self, old: int, new: int) -> None:
        """Have the pivot tables and caches name ``new``, the id the code beside ``old`` took."""
        for name in self._edit._names():
            if PIVOT_PART.search(name):
                data = self._edit.read(name)
                made = pivot_renumbered(data, old, new)
                if made != data:
                    self._edit.set(name, made)

    def _hidden_line_width(self) -> int:
        """Insert > Chart's hidden series line width for this workbook (``hidden_line_width``)."""
        book = self._edit.read(self.workbook_part)
        held = re.search(rb'<(?:\w+:)?workbookPr\b[^>]*?\bdefaultThemeVersion="(\d+)"', book)
        if held is not None:
            return _charts.hidden_line_width(int(held[1]), None)
        rels = self._edit.relationships(self.workbook_part)
        part = next((t for _, typ, t, ext in rels if typ.endswith("/theme") and not ext), None)
        theme = self._edit.read(part) if part is not None and self._edit.exists(part) else None
        return _charts.hidden_line_width(None, theme)

    def _theme_fonts(self) -> tuple[str, str] | None:
        """The theme's minor and major Latin typefaces, or ``None`` without a theme."""
        rels = self._edit.relationships(self.workbook_part)
        part = next((t for _, typ, t, ext in rels if typ.endswith("/theme") and not ext), None)
        if part is None or not self._edit.exists(part):
            return None
        theme = read_theme(xml.etree.ElementTree.fromstring(self._edit.read(part)), part)
        minor, major = theme.minor_fonts.latin, theme.major_fonts.latin
        return (minor, major) if minor and major else None

    # Parts ---------------------------------------------------------------------------------

    def exists(self, name: str) -> bool:
        """Whether the edited package holds part ``name``."""
        return self._edit.exists(name)

    def read(self, name: str) -> bytes:
        """A part as the part changes left it (not the sheets' pending cell changes).

        Raises:
            KeyError: The edited package does not hold ``name``.
        """
        return self._edit.read(name)

    def set(self, name: str, data: bytes) -> None:
        """Replace a part the edited package holds.

        Replacing the workbook part (sheets renamed or removed, say) is reflected at once in
        :attr:`sheet_names`, :meth:`sheet` and :attr:`book`, and ``docProps/app.xml`` lists the
        sheets and names it holds when the package is saved.

        Raises:
            ValueError: The workbook part, while changes made through :attr:`book` are pending.
        """
        if name == self.workbook_part:
            if self._book_edit is not None and self._book_edit.changed:
                raise ValueError("the workbook part is set after changes through book: save first")
            self._edit.set(name, data)
            self._book_edit = None
            self._workbook_set = True
            return
        self._edit.set(name, data)

    def add(self, name: str, data: bytes, content_type: str | None) -> None:
        """Add a part, with an ``Override`` for its content type.

        ``content_type`` ``None`` leaves it to a ``Default`` for its extension
        (:meth:`ensure_default`).

        Raises:
            ValueError: The edited package already holds ``name``.
        """
        self._edit.add(name, data, content_type)

    def remove(self, name: str) -> None:
        """Remove a part, with its ``Override``, the relationships to it and its own rels part.

        A table's part also leaves its sheet's ``<tableParts>``, which goes when it empties.
        """
        sources = [
            (part, rid)
            for _, part, _ in self._sheet_list()
            for rid, kind, target, ext in self._edit.relationships(part)
            if target == name and not ext and kind.endswith("/table")
        ]
        self._edit.remove(name)
        for part, rid in sources:
            self._edit.set(part, _without_table_part(self._edit.read(part), rid))

    def relate(self, source: str, target: str, kind: str, *, external: bool = False) -> str:
        """Relate part ``source`` (``""``: the package) to ``target``; returns the new id.

        ``kind`` is the relationship type; the id is the lowest free ``rIdN``, and the
        relationships part is made if ``source`` has none. An ``external`` target is a URL.
        """
        return self._edit.relate(source, target, kind, external=external)

    def relationships(self, source: str) -> list[tuple[str, str, str, bool]]:
        """``source``'s relationships as edited: (id, type, target part or URL, external)."""
        return self._edit.relationships(source)

    def _chart_style(self, part: str) -> bytes | None:
        """The style part of chart ``part``, or ``None``."""
        found = next((t for _, kind, t, ext in self._edit.relationships(part)
                      if kind == _CHART_STYLE and not ext and self._edit.exists(t)),
                     None)  # fmt: skip
        return self._edit.read(found) if found is not None else None

    def _chart_colors(self, part: str) -> bytes | None:
        """The colors part of chart ``part``, or ``None``."""
        found = next((t for _, kind, t, ext in self._edit.relationships(part)
                      if kind == _CHART_COLORS and not ext and self._edit.exists(t)),
                     None)  # fmt: skip
        return self._edit.read(found) if found is not None else None

    def chart(self, part: str) -> Chart:
        """The chart part ``part`` (``xl/charts/chart1.xml``), to change the chart.

        Its data and references, series, titles, legend, axes, labels, trendlines, error bars and
        colors (:class:`Chart`).

        Raises:
            KeyError: The package has no such part.
        """
        if not self._edit.exists(part):
            raise KeyError(f"no part {part!r}")
        return Chart(self, part)

    def free_name(self, pattern: str) -> str:
        """The first name ``pattern.format(n)``, n = 1, 2, ..., that no part has."""
        return self._edit.free_name(pattern)

    def ensure_default(self, extension: str, content_type: str) -> None:
        """A ``Default`` content type for ``extension``, unless one is there."""
        self._edit.ensure_default(extension, content_type)

    # Reading back and saving ---------------------------------------------------------------

    def _applied(self, stack: ExitStack, full_calc_on_load: bool | None,
                 drop_calc_chain: bool) -> tuple[PackageEdit, _Source]:  # fmt: skip
        """The edit with every change made, and the package its stored bytes come from."""
        edit = self._edit.copy()
        source: _Source = self._source
        stored = self._book
        if self._workbook_set and not (self._book_edit is not None and self._book_edit.changed):
            BookEdit(self._book, edit, self.platform).refresh_app(edit)
        if self._book_edit is not None and self._book_edit.changed:
            self._book_edit.finish(edit, stack)
        added = self._book_edit is not None and self._book_edit.added
        if added or self._workbook_set:  # the cells' writer finds a sheet in the stored workbook
            temp = stack.enter_context(tempfile.TemporaryFile())  # noqa: SIM115
            edit.save_to(temp, self._source)
            temp.seek(0)
            stored = stack.enter_context(Book(temp, self._limits))
            edit, source = PackageEdit(stored.package), temp
        sheets = [s for s in self._sheets.values() if s.changed]
        edits = {s.name: dict(s._cells) for s in sheets if s._cells}
        layouts: dict[str, Layout] = {}
        planned = [(s, change) for s in sheets if (change := s._layout()) is not None]
        if planned:
            styles = self.styles._edit
            book = self._stored_reading(stored)  # the sheets as stored; closed with the package
            for s, change in planned:
                cells, layouts[s.name], _ = plan(book[s.name], change, styles)
                own = edits.setdefault(s.name, {})
                for at, cell in cells.items():  # a cell this sheet also sets keeps its own
                    mine = own.get(at)
                    if isinstance(cell, Edit) and isinstance(mine, Edit):  # spill_merge
                        raise ValueError(f"{s.name}: a merge over a dynamic array whose cell "
                                         f"{_range_ref(*at, *at).partition(':')[0]} this edit "
                                         "also sets: save the package first")  # fmt: skip
                    if mine is None:
                        own[at] = cell
                    elif isinstance(mine, Edit) and mine.style is None:
                        own[at] = mine._replace(style=cell.style)
        left = {p.moved[0] for s in sheets for p in s._pivot_steps if p.moved is not None}
        parted = [s for s in sheets if s._parts_changed or s.part in left]
        if parted:
            reading = self._stored_reading(stored)
            taken, ids = self._taken(reading, edit)
            views = [v for s in parted for v in s._views]
            for v in views:  # before the pivot tables' steps, which write its items
                if isinstance(v, _slicer_parts.AddView):
                    _slicer_parts.add_cache(edit, self.workbook_part, v)
            for s in parted:
                stages = self._stages(edit, reading[s.name], s, taken, ids)
                if stages:
                    layout = layouts.get(s.name) or Layout(rows={})
                    if layout.elements or layout.inserts:
                        stages.insert(0, (layout.elements or {}, layout.inserts or {}))
                    hooks, inserts = combine(stages)
                    layouts[s.name] = layout._replace(elements=hooks, inserts=inserts)
                    edits.setdefault(s.name, {})
            made: dict[int, str] = {}  # the new tables last, those joining another's cache after it
            adds = [(s, a) for s in parted for a in s._pivot_adds]
            for s, a in adds:
                if a.joins is None and a.joins_added is None:
                    made[id(a)] = _add_pivot(edit, self.workbook_part, s.part,
                                             self._with_rules(reading, s, a))  # fmt: skip
            for s, a in adds:
                part = made[id(a.joins_added)] if a.joins_added is not None else a.joins
                if part is not None:
                    _add_joined_pivot(edit, self.workbook_part, s.part,
                                      self._with_rules(reading, s, a), part)  # fmt: skip
            for v in views:
                if isinstance(v, _slicer_parts.RemoveView) and v.cache is not None:
                    _slicer_parts.remove_cache(edit, self.workbook_part, v.kind, v.cache)
        from xlio import _pivot_change

        for part, copies in self._chart_formats.items():
            if edit.exists(part):  # after its table is written
                definition = edit.read(part)
                for done in copies:
                    definition = _pivot_change.with_chart_copied(definition, *done)
                edit.set(part, definition)
        for part, c in self._chart_changes.items():
            if edit.exists(part):  # a chart removed since takes its changes along
                self._write_chart(edit, part, c)
        for before, after in self._cache_edits:
            if edit.exists(before.part):
                data = edit.read(before.part)
                write = (
                    _slicer_write.slicer_xml if isinstance(before, xlio.SlicerCache)
                    else _slicer_write.timeline_xml
                )  # fmt: skip
                edit.set(before.part, write(data, before, after, {}))
        if any(s._pivot_removes for s in parted):
            _remove_pivots(edit, self.workbook_part, reading,
                           [r for s in parted for r in s._pivot_removes])  # fmt: skip
        wanted: dict[str, dict[str, CalculatedColumn | None]] = {}
        for s in sheets:
            for table, column, calculated in s._calculated.values():
                wanted.setdefault(table, {})[column] = calculated
        if wanted:  # after the tables this edit adds, before the styles are written
            apply_calculated(edit, self.workbook_part, [s.part for s in sheets], wanted,
                             self.styles._edit, self._calculated_dxfs)  # fmt: skip
        replace: dict[str, bytes | Callable[[], bytes]] = {}
        if self._styles is not None and self._styles_part is not None:
            replace[self._styles_part] = self._styles.data  # once the sheets are written
        values = {
            s.name: (lambda cached: lambda r, c: cached.get((r, c)))(dict(s._cached))
            for s in sheets
            if s._cached
        }
        apply(
            stored, edit, stack, values,
            edits=edits, layouts=layouts,
            fills={s.name: list(s._fills) for s in sheets if s._fills},
            recalculate={s.name: set(s._marks) for s in sheets if s._marks},
            full_calc_on_load=full_calc_on_load, drop_calc_chain=drop_calc_chain,
            replace=replace,
        )  # fmt: skip
        self._mark_stale(stack, edit, source)
        return edit, source

    def _write_chart(self, edit: PackageEdit, part: str, c: _ChartChanges) -> None:
        """A chart part's waiting changes, written into ``edit``."""
        data, back = _excel_s(edit.read(part), part)
        # a stored chart without a style part: what Excel adds to it has no look
        fresh, style = part in self._added_charts, self._chart_style(part)
        bare = style is None and not fresh
        if c.followed is not None:  # the references as stored; one the edit sets is as given
            data = _following(data, part, c.followed)
        for added in c.pivot_formats:
            data = _charts.with_pivot_formats(data, part, added, whole=False)
        if c.unlink:  # first, so that the edit's own changes of the chart apply to it
            data = _unlinked(data, part)
        if c.series:  # before the changes, which may name the series added
            data = _charts.with_series(data, part, c.series, self._chart_colors(part),
                                       bare=bare)  # fmt: skip
        if c.legend is not _UNCHANGED:
            data = _charts.with_legend(data, part, c.legend, style, bare=bare)
        for place, title in c.titles.items():
            data = _charts.with_title(data, part, title, place, style=style, fresh=fresh)
        for group, settings in c.groups.items():
            data = _charts.with_group(data, part, group, settings)
        for axis, values in c.axes.items():
            if values.get("major_gridlines") or values.get("minor_gridlines"):
                _charts.default_look(style, "gridlines")
            shows = values.get("deleted") is False
            data = _charts.with_axis(
                data, part, axis, values, bare=bare, ticks=shows and self.platform == "windows",
                bare_axes=shows and self._reads_by_excel_2007(),
            )  # fmt: skip
        for group, position in c.labels.items():
            if position is not None:
                _charts.default_look(style, "data labels")
            data = _charts.with_data_labels(data, part, group, position, bare=bare)
        for series, values in c.looks.items():
            data = _charts.with_series_look(data, part, series, values,
                                            bare=bare, fresh=fresh,
                                            colors=self._chart_colors(part))  # fmt: skip
        data = _charts.with_changes(
            data, part, c.references, c.caches, c.contents, c.extensions)  # fmt: skip
        for group, settings in c.groups.items():  # after the data, whose points it counts
            if settings.get("vary_colors") == "1":
                data = _charts.with_varied_points(data, part, group, self._chart_colors(part),
                                                  bare=bare)  # fmt: skip
        for where in c.formats:
            data = _charts.without_format(data, part, where)
        for where in c.removals:
            data = _charts.without(data, part, where)
        if fresh:  # Insert > Chart's pie and doughnut: every ring colored by point
            data = _charts.with_ring_points(data, part, self._chart_colors(part))
            # its hidden stock and scatter lines as wide as the workbook's theme version makes them
            data = _charts.with_hidden_line_width(data, part, self._hidden_line_width())
        for where in c.inserted_axes:  # from the categories as written
            data = _charts.with_inserted_axis(data, part, where)
        if c.pivot_source is not None:
            data = _charts.with_pivot_source(data, part, c.pivot_source)
        edit.set(part, back(data))

    def _same_source(self, book: xlio.Workbook, cache: xlio.PivotCache) -> bool:
        """Whether a stored pivot cache's source holds in ``book`` what it holds as stored."""
        if self._reading is None:
            self._reading = xlio.Workbook(self._book)
        if cache.part not in self._reading.parts:
            return False
        if cache.part not in self._stored_digests:  # the stored package's never changes
            stored = self._reading._pivot_cache(cache.part)
            self._stored_digests[cache.part] = _pivot_stale.source_digest(self._reading, stored)
        was = self._stored_digests[cache.part]
        return was is not None and was == _pivot_stale.source_digest(book, cache)

    def _mark_stale(self, stack: ExitStack, edit: PackageEdit, source: _Source) -> None:
        """Take the clean mark off each pivot cache whose source this edit leaves different.

        As Excel does when a source cell changes, on both platforms: a cache older than its source
        already keeps its mark where the edit changes nothing of the source. Only marked caches are
        compared, and only where the edit changed the source's sheet, table or name.
        """

        def changed(name: str) -> bool:
            return edit.changed(name) or self._edit.changed(name)

        def clean() -> list[str]:
            parts = (t for _, kind, t, external in edit.relationships(self.workbook_part)
                     if kind.endswith("/pivotCacheDefinition") and not external)  # fmt: skip
            return [t for t in parts if edit.exists(t) and marked_clean(edit.read(t))]

        touched = any(s._cells or s._cached or s._fills or s._clears for s in self._sheets.values())
        names = [n for _, n, _ in self._sheet_list()]
        if not (touched or any(map(changed, names))) and not (
            self._book_edit is not None and self._book_edit.changed
        ):
            return
        marked = clean()
        if not marked or not self._may_be_stale(marked, changed):
            return
        kept = [part for part in marked if self._source_kept(part, changed)]
        if len(kept) == len(marked) and not _CHECK:
            return  # no source can differ: the edited package need not be read back
        temp = stack.enter_context(tempfile.TemporaryFile())  # noqa: SIM115
        edit.save_to(temp, source)
        temp.seek(0)
        with xlio.open(temp, limits=self._limits) as book:
            for part in marked:
                if part in kept and not _CHECK:
                    continue
                if self._stays_clean(book, part, changed):
                    continue
                if part in kept:
                    raise AssertionError(f"{part}: its source was taken as kept, and differs")
                found = _pivot_stale.compared(book, _pivot_cache(book, part))
                if not isinstance(found, str) and found[0]:
                    edit.set(part, with_clean_mark(edit.read(part), False))

    def _stays_clean(self, book: xlio.Workbook, part: str, changed: Callable[[str], bool]) -> bool:
        """Whether a marked cache keeps its mark without its source being compared."""
        cache = _pivot_cache(book, part)
        at = _pivot_stale.source_range(book, cache)
        if isinstance(at, str):
            return True
        by_name = cache.source is not None and cache.source.name is not None
        if not changed(book[at[0]].part) and not (
            by_name and (changed(self.workbook_part)
                         or any(changed(t.part) for t in book[at[0]].tables))
        ):  # fmt: skip
            return True
        return not changed(part) and self._same_source(book, cache)

    def _source_kept(self, part: str, changed: Callable[[str], bool]) -> bool:
        """Whether the stored package alone shows a marked cache's source left as it is.

        So where every change waiting is a cell's value, cached value or mark, none inside the
        source's range, and no part a source is read from was replaced (the workbook part, the
        cache's, the sheet's, the shared strings, the tables): only edited cells change in a
        written sheet, and shared strings are only added. Then the source holds what it held.
        """
        if changed(part) or changed(self.workbook_part) or not self._only_cells():
            return False
        if self._reading is None:
            self._reading = xlio.Workbook(self._book)
        reading = self._reading
        if part not in reading.parts:
            return False
        at = _pivot_stale.source_range(reading, reading._pivot_cache(part))
        if isinstance(at, str):
            return False
        name, (r1, c1, r2, c2), _ = at
        sheet = reading[name]
        strings = [r.target_part for r in reading.parts.relationships(self.workbook_part)
                   if r.type.endswith("/sharedStrings") and r.target_part is not None]  # fmt: skip
        tables = [t.part for s in reading.sheets if s.kind == "worksheet" for t in s.tables]
        if any(self._edit.changed(p) for p in (sheet.part, *strings, *tables)):
            return False
        if part not in self._stored_digests:
            stored = reading._pivot_cache(part)
            self._stored_digests[part] = _pivot_stale.source_digest(reading, stored)
        if self._stored_digests[part] is None:
            return False
        edited = self._sheets.get(name)
        if edited is None:
            return True
        at_cells = (*edited._cells, *edited._cached, *edited._marks)
        return not any(r1 <= r <= r2 and c1 <= c <= c2 for r, c in at_cells)

    def _only_cells(self) -> bool:
        """Whether every change waiting is a sheet cell's value, cached value or mark."""
        if self._book_edit is not None and self._book_edit.changed:
            return False
        if self._workbook_set or self._cache_edits:
            return False
        fresh = vars(Sheet("", ""))
        for s in self._sheets.values():
            for k, v in vars(s).items():
                if k in _CELL_STATE or callable(v) or k not in fresh:
                    continue
                if v != fresh[k]:
                    return False
        return True

    def _may_be_stale(self, marked: Sequence[str], changed: Callable[[str], bool]) -> bool:
        """Whether the edit may have changed the source of a cache of ``marked``.

        Read in the stored package, without writing the edited one: ``False`` only where the
        workbook part is unchanged (no sheet or name renamed, added or removed) and each cache's
        source is a range whose sheet, and that sheet's tables, the edit leaves as they were.
        """
        if changed(self.workbook_part):
            return True
        if self._reading is None:
            self._reading = xlio.Workbook(self._book)
        reading = self._reading
        for part in marked:
            if part not in reading.parts:
                return True
            at = _pivot_stale.source_range(reading, reading._pivot_cache(part))
            if isinstance(at, str):
                return True
            sheet = reading[at[0]]
            if changed(sheet.part) or any(changed(t.part) for t in sheet.tables):
                return True
        return False

    def _rule_stages(self, sheet: xlio.Sheet, s: Sheet) -> list[Stage]:
        """Where the sheet's conditional formats apply once its pivot tables are laid out."""
        here = [p for p in s._pivot_steps if p.moved is None]
        gone = [p for other in self._sheets.values() for p in other._pivot_steps
                if p.moved is not None and p.moved[0] == s.part]  # fmt: skip
        ruled: dict[int, Sequence[Box] | None] = {}
        laid = {p.part for p in (*s._pivot_steps, *gone, *s._pivot_removes)}
        for part, changes in s._early.items():
            ruled |= {} if part in laid else _pivot_rules.boxes_of(changes)
        for p in here:
            ruled |= {**p.ruled, **_pivot_rules.boxes_of(s._late.get(p.part, {}))}
        ruled |= {k: None for p in (*gone, *s._pivot_removes) for k in p.ruled}
        values = [b for p in here if p.carried is None and (b := _value_cells(p)) is not None]
        moves = [(p.carried, p.moved is None, True) for p in s._pivot_steps
                 if p.carried is not None]  # fmt: skip
        moves += [(p.carried, True, False) for p in gone if p.carried is not None]
        stages: list[Stage] = []
        stored = len(sheet._structure.conditional_formats)
        if stored and (ruled or values or moves):
            number = max((r.priority or 0 for f in sheet.conditional_formats for r in f.rules),
                         default=0)  # fmt: skip
            stages.append(_pivot_conditions.stage(ruled, values, moves, (stored, number)))
        come = [self._lifted(p) for p in s._pivot_steps if p.moved is not None]
        stages += [_pivot_conditions.added(rules, stored) for rules in come if rules.priorities]
        return stages

    def _write_pivots(self, edit: PackageEdit, sheet: xlio.Sheet, s: Sheet) -> None:
        """The sheet's pivot tables, each naming its conditional formats by their priorities.

        Rules written first move the sheet's down, and so the numbers its tables hold: those added
        there (capture ``pivot_conditions_made``), and those of a table that comes from another
        sheet (capture ``pivot_conditions_more``).
        """
        made = self._made(sheet, s)
        down = len(self._written(s)) if s._formats and s._formats[0].first else 0
        numbers: dict[str, dict[int, int]] = {}
        for p in reversed(s._pivot_steps):  # the last to come goes first
            if p.moved is not None:
                own = self._lifted(p).priorities
                numbers[p.part] = {k: v + down for k, v in own.items()}
                down += len(own)
        for p in s._pivot_steps:
            stay = {c.priority: c.priority + down for c in p.conditions}
            _write_pivot(edit, p, self.platform, {**numbers.get(p.part, stay), **made},
                         s._late.get(p.part, {}))  # fmt: skip
        if not down and not s._early:
            return
        mine = {p.part for other in self._sheets.values()
                for p in (*other._pivot_steps, *other._pivot_removes)}  # fmt: skip
        for table in sheet.pivot_tables:
            if table.part in mine or not edit.exists(table.part):
                continue
            data = unprefixed(edit.read(table.part))
            changes = s._early.get(table.part, {})
            data = _pivot_moves.with_rules(data, _pivot_rules.areas_of(changes))
            held = _pivot_conditions.read_conditions(xml.etree.ElementTree.fromstring(data))
            if held or changes:
                edit.set(table.part, _pivot_moves.conditions(
                    data, lambda area: area,
                    priorities={**{c.priority: c.priority + down for c in held}, **made},
                ))  # fmt: skip

    def _made(self, sheet: xlio.Sheet, s: Sheet) -> dict[int, int]:
        """The priorities of the rules this edit makes for pivot tables, by their token."""
        steps = self._written(s)
        return {f.token: n for f, n in zip(steps, numbered(steps, self._last(sheet, s)),
                                           strict=True) if f.table is not None}  # fmt: skip

    def _last(self, sheet: xlio.Sheet, s: Sheet) -> int:
        """The last priority on the sheet before the rules this edit adds."""
        held = [r.priority or 0 for f in sheet.conditional_formats for r in f.rules]
        moved = [p for p in s._pivot_steps if p.carried is not None]
        # those a table brings go first, those it lands on may go last
        return (max(held, default=0) + (len(held) if moved else 0)
                + sum(len(self._lifted(p).priorities) for p in moved if p.moved))  # fmt: skip

    def _written(self, s: Sheet) -> list[FormatStep]:
        """The rules ``s`` adds, each where it applies once the pivot tables are laid out.

        Without those of a pivot table that went with the items they name.
        """
        out = []
        for f in s._formats:
            if f.table is not None:
                boxes = self._rule_boxes(s, f.table, f.token)
                if boxes is None:
                    continue
                f.placed = list(boxes)
            out.append(f)
        return out

    def _rule_boxes(self, s: Sheet, table: str, token: int) -> Sequence[Box] | None:
        late = s._late.get(table, {}).get(token)
        if late is not None:
            return late.boxes
        for p in reversed(s._pivot_steps):
            if p.part == table:
                placed: Sequence[Box] | None = p.ruled.get(token)
                return placed
        return s._early[table][token].boxes

    def _laid_out(self, s: Sheet) -> bool:
        """Whether this edit lays out a pivot table of ``s`` anew, or takes one from it."""
        return bool(s._pivot_steps) or any(
            p.moved is not None and p.moved[0] == s.part
            for other in self._sheets.values() for p in other._pivot_steps
        )  # fmt: skip

    def _rule_tables(self, s: Sheet) -> list[_pivot_rules.Table] | None:
        """The pivot tables of ``s`` as the edit has them, then the rules no table names.

        ``None``: the sheet has none.
        """
        if self._reading is None:
            self._reading = xlio.Workbook(self._book)
        stored = next((w for w in self._reading.sheets
                       if w.part == s.part and w.kind == "worksheet"), None)  # fmt: skip
        tables = stored.pivot_tables if stored is not None else ()
        if not (tables or s._pivot_steps or s._pivot_adds):
            return None
        laid = {p.part for other in self._sheets.values()
                for p in (*other._pivot_steps, *other._pivot_removes)}  # fmt: skip
        own: dict[int, _pivot_rules.Rule] = {}
        for f in stored.conditional_formats if stored is not None else ():
            boxes = [b for r in f.sqref.split() if (b := parse_box(r)) is not None]
            if f.pivot:
                visual = {r.type for r in f.rules} <= {"dataBar", "colorScale", "iconSet"}
                rule = _pivot_rules.Rule(tuple(boxes), visual)
                own |= {r.priority: rule for r in f.rules if r.priority is not None}
        looks = {f.token: f.rule.type in ("dataBar", "colorScale", "iconSet")
                 for f in s._formats if f.table is not None}  # fmt: skip
        named: set[int] = set()
        out = []

        def add(key: str, name: str, at: object, read: Callable[[], xlio.PivotTable],
                rules: Mapping[int, Sequence[Box] | None], kept: dict[str, _pivot_rules.Changes],
                ) -> None:  # fmt: skip
            changes = kept.setdefault(key, {})
            now = {**rules, **_pivot_rules.boxes_of(changes)}
            out.append(_pivot_rules.Table(
                key, name, lambda: self._shape(key, at, read),
                {k: _pivot_rules.Rule(tuple(v), looks.get(k, k in own and own[k].visual))
                 for k, v in now.items() if v is not None}, changes,
            ))  # fmt: skip

        for t in tables:
            root = self._reading.parts.xml(t.part)
            numbers = {c.priority for c in _pivot_conditions.read_conditions(root)}
            named |= numbers
            if t.part not in laid:
                add(t.part, t.name, t, lambda t=t: t,  # type: ignore[misc]
                    {k: own[k].boxes for k in numbers if k in own}, s._early)  # fmt: skip
        for p in {p.part: p for p in s._pivot_steps}.values():
            add(p.part, p.renamed or p.table.name, p, lambda p=p: self._refreshed(p),  # type: ignore[misc]
                p.ruled, s._late)  # fmt: skip
        for a in s._pivot_adds:
            add("+" + a.name.casefold(), a.name, a, lambda a=a: _added_table(a),  # type: ignore[misc]
                {}, s._late)  # fmt: skip
        add("", "", None, lambda: None,  # type: ignore[arg-type,return-value]
            {k: v.boxes for k, v in own.items() if k not in named}, s._early)  # fmt: skip
        return out

    def _shape(
        self, key: str, at: object, read: Callable[[], xlio.PivotTable]
    ) -> _pivot_select.Shape | None:
        """The values of a pivot table as ``at`` has it, kept while that stands.

        ``None`` for one over an OLAP cube, whose rules are not captured: the sheet's own.
        """
        held = self._shapes.get(key)
        if held is None or held[0] is not at:
            table = read() if at is not None else None
            cube = table is not None and any(
                "ierarchies" in u.path for u in (*table.unparsed, *table.cache.unparsed)
            )
            shape = None if table is None or cube else _pivot_select.shape(table)
            held = self._shapes[key] = (at, shape)
        return held[1]

    def _refreshed(self, p: _PivotStep) -> xlio.PivotTable:
        """The table of ``p`` as this edit leaves it."""
        edit = self._edit.copy()
        _write_pivot(edit, p._replace(writes_cache=False, own_cache=False, renamed=None,
                                      moved=None), self.platform)  # fmt: skip
        root = xml.etree.ElementTree.fromstring(edit.read(p.part))
        return read_pivot_table(root, p.part, p.table.cache)

    def _with_rules(self, reading: xlio.Workbook, s: Sheet, a: _PivotAdd) -> _PivotAdd:
        """A new pivot table with the rules added over its values."""
        changes = s._late.get("+" + a.name.casefold())
        if not changes:
            return a
        data = _pivot_moves.with_rules(a.table_data, _pivot_rules.areas_of(changes))
        made = self._made(reading[s.name], s)
        return a._replace(table_data=_pivot_moves.conditions(data, lambda x: x, priorities=made))

    def _lifted(self, p: _PivotStep) -> _pivot_conditions.Lifted:
        """The rules a pivot table moved to another sheet takes along."""
        assert p.moved is not None
        assert p.carried is not None
        there = p.moved[1]
        late = next((s._late.get(p.part, {}) for s in self._sheets.values() if s.part == there), {})
        ruled = {**p.ruled, **_pivot_rules.boxes_of(late)}
        return _pivot_conditions.lifted(
            self._edit.read(p.moved[0]), ruled, p.carried, _value_cells(p)
        )

    def _stages(
        self, edit: PackageEdit, sheet: xlio.Sheet, s: Sheet, taken: _Names, ids: list[int]
    ) -> list[Stage]:
        """Each writer's hooks and inserts for ``s``, in the order they run."""
        stages: list[Stage] = []
        # the formats cleared before a pivot table is laid out anew, and those after
        early = [c for c in s._clears if c.kind == "conditional_formats" and not c.after]
        if early:
            stages.append((prepare_clears(edit, sheet, s.part, early), {}))
        stages += self._rule_stages(sheet, s)
        if rest := [c for c in s._clears if c not in early]:
            stages.append((prepare_clears(edit, sheet, s.part, rest), {}))
        if formats := self._written(s):
            styles = self.styles._edit
            stages.append(prepare_formats(
                formats, styles.add_dxf, styles.dxf_number_format,
                last_priority=self._last(sheet, s),
                stored=len(sheet._structure.conditional_formats),
            ))  # fmt: skip
        for v in s._views:
            if isinstance(v, _slicer_parts.AddView):
                stage = _slicer_parts.add_view(edit, s.part, v)
                stages += [stage] if stage is not None else []
            elif isinstance(v, _slicer_parts.SetView):
                _slicer_parts.set_view(edit, s.part, v)
            else:
                stages += _slicer_parts.remove_view(edit, s.part, v.kind, v.name)
        stages += [remove_moved(edit, s.part, d) for d in s._drawing_cuts]
        for parts in s._chart_removes:
            stages.append(remove_charts(edit, s.part, parts))
        if s._pictures:
            stages.append(prepare_pictures(edit, s.part, s._pictures))
        if s._panes is not None or s._selection is not None:
            rows, columns = s._panes if s._panes is not None else (None, None)
            stages.append(freeze_stage(rows, columns, s._selection))
        if s._protection is not None:
            stages.append(protection_stage(s._protection[0]))
        if s._page is not None:
            stages.append(page_stage(s._page))
        if s._outline_props is not None:
            stages.append(outline_stage(s._outline_props.get("summary_below"),
                                        s._outline_props.get("summary_right")))  # fmt: skip
        if s._autofilter is not None:
            stages.append(autofilter_stage(s._autofilter[0]))
        if s._sort_state is not None:
            stages.append(sort_state_stage(s._sort_state[0]))
        if s._notes:
            stages.append(prepare_notes(edit, s.part, self.workbook_part, s._notes,
                                        self.platform))  # fmt: skip
        if s._replies:
            add_replies(edit, s.part, self.workbook_part, s._replies)
        xr = _declares_revision(edit, s.part)
        if s._validations:
            stages.append(prepare_validations(s._validations, xr))
        if s._sparklines:
            had = {cell_ref(at) for g in sheet.sparkline_groups for _, at in g.sparklines}
            for g in s._sparklines:
                for _, at in g.sparklines:
                    if cell_ref(at) in had:
                        raise ValueError(f"the cell {at} has a sparkline already")
            stages.append(prepare_sparklines(s._sparklines, _declares(edit, s.part, _REVISION2)))
        if s._links:
            stages.append(prepare_links(edit, sheet, s.part, s._links, xr))
        if s._tables:
            _, hooks, inserts = prepare_tables(edit, sheet, s.part, s._tables, taken, ids)
            stages.append((hooks, inserts))
        if s._table_copies:
            from xlio._clear import parse_box

            boxes = [b for t in sheet.tables if edit.exists(t.part)
                     and (b := parse_box(t.ref)) is not None]  # fmt: skip
            boxes += [b for m in sheet.merges if (b := parse_box(m)) is not None]
            boxes += [t.box for t in s._tables]
            styles = self.styles._edit
            stages.append(prepare_table_copies(
                edit, s.part, s._table_copies, taken, ids, boxes,
                lambda k: styles.add_dxf(styles.records["dxfs"][k]),
            ))  # fmt: skip
        self._write_pivots(edit, sheet, s)
        for part, state in s._table_sorts.items():
            edit.set(part, table_sort_xml(edit.read(part), state))
        stages += [
            prepare_comment_copies(edit, s.part, dataclasses.replace(c, platform=self.platform))
            for c in s._comment_copies
        ]
        stages += [prepare_drawing_copies(edit, s.part, d) for d in s._drawing_copies]
        return stages

    def save_to(
        self,
        out: BinaryIO,
        *,
        full_calc_on_load: bool | None = None,
        drop_calc_chain: bool = False,
    ) -> None:
        """Write the edited package to the binary stream ``out`` (to hand it on without a file).

        Args:
            out: Where the package goes, written from its current position.
            full_calc_on_load: ``True`` asks Excel to recalculate every formula when it opens
                the file, ``False`` removes a request the file holds, ``None`` leaves the
                workbook part as it is.
            drop_calc_chain: Remove the calculation chain; without it, the chain loses the
                entries of formulas the edits remove, as Excel's save prunes it.
        """
        key = (_generation, self.platform, full_calc_on_load, drop_calc_chain)
        empty = isinstance(out, io.BytesIO) and out.tell() == 0 and _length(out) == 0
        if empty and self._last_write is not None and self._last_write[0] == key:
            if _CHECK:
                again = io.BytesIO()
                self._write_fresh(again, full_calc_on_load, drop_calc_chain)
                if again.getvalue() != self._last_write[1]:
                    raise AssertionError("a remembered write differs from the package written now")
            out.write(self._last_write[1])
            return
        before = self._write_state()
        self._write_fresh(out, full_calc_on_load, drop_calc_chain)
        if empty:
            kept = self._write_state() == before
            self._last_write = (key, cast(io.BytesIO, out).getvalue()) if kept else None

    def _write_state(self) -> tuple[object, ...]:
        """What a write may change and the next write reads.

        The changes counted, the values drawn, the formats added to the styles (a merge's own)
        and the package's counters. A write that leaves it as it was gives the same bytes
        again; one that changes it (a merge's cells given new formats) is not given again.
        """
        styles = None if self._styles is None else self._styles._edit
        grown = None if styles is None else (
            sum(len(v) for v in styles._added.values()), len(styles._sorted))  # fmt: skip
        return (_generation, _fresh.draws, grown, len(self._calculated_dxfs), self._rules_made,
                len(self._shapes))  # fmt: skip

    def _write_fresh(
        self, out: BinaryIO, full_calc_on_load: bool | None, drop_calc_chain: bool
    ) -> None:
        with ExitStack() as stack:
            edit, source = self._applied(stack, full_calc_on_load, drop_calc_chain)
            edit.save_to(out, source)

    def save(
        self,
        target: str | os.PathLike[str] | None = None,
        *,
        full_calc_on_load: bool | None = None,
        drop_calc_chain: bool = False,
    ) -> None:
        """Write the edited package to ``target`` (``None``: the source path), atomically.

        The file is written to a temporary file beside it and moved into place, so a failure
        leaves it as it was. Arguments after ``target`` as for :meth:`save_to`.

        Raises:
            ValueError: No ``target`` given for a package opened from a stream.
        """
        if target is None:
            if not isinstance(self._source, (str, os.PathLike)):
                raise ValueError("a package opened from a stream needs a target")
            target = self._source
        with ExitStack() as stack:
            new = not os.path.exists(target)
            edit, source = self._applied(stack, full_calc_on_load, drop_calc_chain)
            edit.save(target, source)
            if new and source is not self._source and isinstance(self._source, (str, os.PathLike)):
                shutil.copymode(self._source, target)  # the source file's mode, as a save keeps

    def workbook(self) -> xlio.Workbook:
        """The edited state, read as :func:`xlio.open` reads a file; close it when done.

        Every change so far is in it, the sheets' pending cell changes and the styles included;
        the package keeps them pending until it is saved.
        """
        buffer = io.BytesIO()
        self.save_to(buffer)
        buffer.seek(0)
        return xlio.open(buffer, limits=self._limits)

    # Closing -------------------------------------------------------------------------------

    def close(self) -> None:
        """Release the source file; nothing is saved."""
        self._book.close()

    def __enter__(self) -> Package:
        return self

    def __exit__(self, *exc: object) -> None:
        self.close()


_CACHE_SETTINGS = ("auto_refresh", "refresh_on_load", "save_data", "missing_items_limit")


class Workbook:
    """The workbook's sheets and names as an edit changes them (from :attr:`Package.book`).

    Written as Excel writes them (captures ``book_apply`` and ``book_ops``, Excel for Mac and for
    Windows): ``sheetId``, sheet-level names' ``localSheetId`` and the active tab follow their
    sheets, names keep Excel's order, and ``docProps/app.xml`` lists the sheets and the names
    that refer to ranges. Each call is one edit, checked when it is made: one Excel refuses
    raises ``ValueError`` (``KeyError`` for a sheet or name the workbook lacks) and changes
    nothing. Excel makes a sheet it adds or moves the active one; these calls change the active
    sheet only where a call asks for it.

    A sheet's ``position`` counts as :attr:`xlio.Sheet.index` does: 0-based, among the sheets
    :attr:`xlio.Workbook.sheets` lists (chart sheets included). Parts and relationships keep
    their names, and an added sheet's part goes at the end of the package (``QUIRKS.md``,
    "Parts and relationships keep their names").
    """

    def __init__(self, package: Package) -> None:
        self._package = package

    @property
    def _edit(self) -> BookEdit:
        return self._package._books()

    def _listed(self) -> list[_SheetEntry]:
        return [s for s in self._edit.model.sheets if s.part is not None]

    def refresh_pivots(
        self, refreshes: Mapping[tuple[str, str], PivotRefresh]
    ) -> dict[tuple[str, str], str]:
        """Refresh pivot tables, those sharing a cache together, as Excel refreshes a cache.

        Excel refreshes every pivot table on a cache when it refreshes one of them; here each
        table on a cache this call touches needs its refresh, and the cache and its records are
        written once, from the tables' refreshes together: one source, and each field's shared
        items and number format as the refreshes that give them agree on. Each table is
        written as :meth:`Sheet.refresh_pivot` writes it.

        Args:
            refreshes: Each table's refresh, by its sheet and name (case aside).

        Returns:
            Each table's new range, by the same keys.

        Raises:
            KeyError: No such sheet or pivot table.
            ValueError: A table of a touched cache left out; refreshes of one cache that
                disagree on the source, a field's shared items or number format, or who
                refreshed it; or anything :meth:`Sheet.refresh_pivot` refuses.
        """
        package = self._package
        steps = {key: package._pivot_step(*key, True) for key in refreshes}
        keys = {(sheet.casefold(), name.casefold()) for sheet, name in refreshes}
        caches: dict[str, list[tuple[str, str]]] = {}
        for key, step in steps.items():
            caches.setdefault(step.cache, []).append(key)
            missing = [o for o in step.sharing if (o[0].casefold(), o[1].casefold()) not in keys]
            if missing:
                other_sheet, other = missing[0]
                raise ValueError(f"pivot table {other!r} on sheet {other_sheet!r} shares a "
                                 f"cache with {key[1]!r} and needs its refresh too")  # fmt: skip
        out: dict[tuple[str, str], str] = {}
        lost: list[_PivotStep] = []
        touched = self._touched(refreshes)
        with _all_or_nothing(touched):  # a refusal leaves no table refreshed
            for members in caches.values():
                group = [(steps[k], refreshes[k]) for k in members]
                group = _slicers_applied(group, package.platform)
                merged = _merged([refresh for _, refresh in group])
                kept, renewed = _off([step for step, _ in group])
                for k, (key, (step, refresh)) in enumerate(zip(members, group, strict=True)):
                    step = step._replace(
                        cache_refresh=merged, writes_cache=k == 0, kept=kept, renewed=renewed
                    )
                    out[key] = package.sheet(key[0])._refresh(step, refresh)
                lost.append(group[0][0])
        for step in lost:
            package.sheet(step.sheet)._drop_views(step)
        return out

    def _touched(
        self, refreshes: Mapping[tuple[str, str], PivotRefresh], more: Iterable[str] = ()
    ) -> list[Sheet]:
        names = [*(k[0] for k in refreshes), *more]
        return list({n.casefold(): self._package.sheet(n) for n in names}.values())

    def set_pivot_table(
        self,
        table: tuple[str, str],
        definition: xlio.PivotTable,
        refreshes: Mapping[tuple[str, str], PivotRefresh],
        *,
        cell: tuple[str, int, int] | None = None,
    ) -> dict[tuple[str, str], str]:
        """Change a pivot table to ``definition``, as Excel changes one that exists.

        The definition is the table the reader gives (``Sheet.pivot_tables``) with what changes
        replaced, so that it says the whole table::

            wanted = dataclasses.replace(
                table, data_fields=(*table.data_fields, xlio.DataField("", 3, "max")),
                row_grand_totals=False,
            )
            package.book.set_pivot_table(("Report", "PT"), wanted, {("Report", "PT"): refresh})

        Only what differs is written, as Excel for Windows and for Mac write it (capture
        ``pivot_changes``: the form, totals, captions, texts, merged labels and style; a field's
        subtotals, form, labels, blank lines, sort, caption and items; the data fields, their
        function, name, number format and Show Values As, and the values field's place; a page
        field's item); the rest of the definition stays. The table's filters by label, value, date
        and Top 10 are written as Excel's object model writes those it adds
        (``tests/files/pivot_set_filters.xlsx``), in their order, which decides between two filters
        by value; one given back stays as it is stored, and a timeline's stays whether given or not
        (:meth:`set_timeline_selection` changes it). The table given back as it was changes
        nothing but its cells.

        What a computation decides is the refresh's and is not read from the definition: the range,
        the lines, the cache's items. Excel computes a change over the records the pivot cache
        holds, not over the source's cells changed since, and so are ``refreshes``: each from
        :meth:`xlio.PivotCache.records`, with the new definition. Who refreshed the cache and when
        stay; of :class:`PivotRefresh`, ``refreshed`` is the day relative dates count from, and
        ``refreshed_by`` and ``number_formats`` are not read. Another ``cache.source`` is a
        refresh (Change Data Source): its records are the new source's, and it is stamped. Where
        another table or a slicer reads the cache, Excel makes the table a cache of its own, and a
        slicer that filters another table too leaves it; ``refreshes`` is then its own alone.

        The definition's ``cache.auto_refresh``, ``refresh_on_load``, ``save_data`` and
        ``missing_items_limit`` are the cache's, and so every table's on it. With ``save_data`` off
        the records are not saved: no edit computes over them again before a refresh. A limit on
        the items gone from the source drops them at the next refresh.

        A field's ``axis`` and ``data_field`` follow the fields on the rows, columns, pages and
        values unless given otherwise than the table had them. The values field (``-2``) goes last
        on the columns where two data fields have it nowhere, or to the axis and place it had
        before, and goes with the second. A field may be both on an axis and in the values, as
        :meth:`Sheet.add_pivot_table` builds one: the definition says both.

        The conditional formats of the table's fields go where their cells go, as at a refresh
        (:meth:`Sheet.refresh_pivot`), and to the other sheet with a table moved there, before its
        own; those naming a field or a data field that leaves go with it, for good.

        Fields move between the rows, the columns and the page fields, leave the table and come
        back, as Excel moves them (capture ``pivot_field_moves``): a field keeps its items, settings
        and filters wherever it goes, off the table too, until a refresh empties the items of one
        that is off it (not a slicer's, nor one a format of the table's still names). Filters by
        label, value and date do not go to the page fields, nor does a sort at an item of a field
        no longer across from it: leave them out. A field with items hidden comes to the page fields
        with several chosen; a page field's one item chosen is lost as it leaves. New page fields
        push the table down where they need the room. The table's own formats follow their
        fields; those of a field or a data field that leaves are gone for good, as are some of
        single label cells when a field changes place. A table that a filled cell keeps from being
        drawn is changed all the same and collapses to one cell, as at a refresh
        (:meth:`Sheet.refresh_pivot`); Excel asks nothing before it (capture ``pivot_blocked``,
        both platforms).

        A field is grouped or ungrouped by the definition's ``cache`` (capture ``pivot_regroup``):
        numbers in place, their field's :class:`xlio.FieldGroup` given or gone; dates and items by
        hand by fields added after the cache's others, or left out, the field they group naming the
        last of them as its ``parent``; ``fields`` then has a field for each, placed on the axes
        like the others. The pivot cache's fields are its tables', so ``refreshes`` gives every
        table on the cache. In the others Excel puts fields grouping dates before the dates they
        group, where those are on the rows or the columns, the coarsest first, and those grouping
        by hand on no axis; as they go, dates that are on no axis take their place. Numbers grouped
        or ungrouped lose their items' names, hidden items and formats in every table.

        Args:
            table: The pivot table, its sheet's name and its own (case aside).
            definition: The table as it should be, its fields by their index in the cache. A data
                field's ``name`` ``""`` is the one Excel gives (``Max of Amount``); a data field
                the file itself leaves without a name, given back as read, keeps none.
            refreshes: The table's refresh, and those of the tables a slicer connects it with,
                whose marks of items without data they share, by sheet and name.
            cell: Where the table goes, its sheet's name and the row and column of its top left,
                below its page fields, 1-based; ``None``: where it is. As Excel moves a table cut
                and pasted (capture ``pivot_moved``): its page fields go with it, its slicers'
                caches name the other sheet, and the columns keep their widths. A PivotChart of
                it follows, moved or renamed (capture ``pivot_chart_moved``): its ``pivotSource``
                names the table as it then is, its references move with the cells, and its caches
                stay; the file's name in it stays too (:meth:`Chart.set_pivot_source`).

        Returns:
            Each table's new range, by the keys of ``refreshes``.

        Raises:
            KeyError: No such sheet or pivot table.
            ValueError: A definition of other fields or one that contradicts itself, named (an index
                past the fields, items or data fields, a field on two axes, a filter by a data
                field that is not there, two data fields of one name); a name another pivot table of
                the sheet has, or a new one or a new sheet for a table a newer chart shows; a
                ``cell`` without room above for the page fields, or over a value, a table, another
                pivot table or merged cells, or onto or off conditional formats added in this edit,
                or to another sheet after its own changed in this edit; a filter Excel refuses (a
                second label or date filter, or a second value filter, on a field; a label filter on
                dates, a date filter on none, one on a page field; a negative Top 10 sum, whose file
                it does not open); a field with calculated items on the page fields, or grouped; a
                field grouped otherwise than before without ungrouping it first, or one a slicer or
                a timeline filters by; another change not captured; a calculated field or item
                changed (:meth:`set_calculated_fields`, :meth:`set_calculated_items`); a refresh
                left out or computed from other values than the records; or anything
                :meth:`Sheet.refresh_pivot`
                refuses. Nothing is written.
        """

        def change(step: _PivotStep, refresh: PivotRefresh) -> _PivotStep:
            return self._changed(step, definition, refresh, cell)

        from xlio import _pivot_change

        step = self._package._pivot_step(*table, True)
        source = definition.cache.source
        plan = _pivot_regroup.planned(step.table.cache, definition.cache)
        held, given = (tuple(getattr(c, k) for k in _CACHE_SETTINGS)
                       for c in (step.table.cache, definition.cache))  # fmt: skip
        if given != held:  # the cache's: each table's on it
            if plan is not None or source != step.table.cache.source:
                raise ValueError("a setting of the pivot cache changed with the source or a "
                                 "grouping: one, then the other")  # fmt: skip

            def switched(step: _PivotStep, refresh: PivotRefresh) -> _PivotStep:
                data = _pivot_change.with_cache_settings(
                    unprefixed(step.cache_data), step.table.cache, definition.cache)  # fmt: skip
                return self._changed(_with_cache(step, data, step.table.calculated_items),
                                     definition, refresh, cell)  # fmt: skip

            return self._edited([table], refreshes, switched)
        if plan is not None:
            if source != step.table.cache.source:
                raise ValueError("a field grouped or ungrouped as the source changes: one, then "
                                 "the other")  # fmt: skip
            return self._regrouped(table, definition, refreshes, cell, plan)
        if source == step.table.cache.source:
            return self._edited([table], refreshes, change)
        if len(refreshes) != 1:
            raise ValueError("a pivot table whose source changes needs its own refresh alone")
        ((key, refresh),) = refreshes.items()  # another source: a refresh that reads it
        step = change(step, refresh)
        cache = _pivot_change.with_source(unprefixed(step.cache_data), source)
        step = _with_cache(step, cache, step.table.calculated_items)
        names = [f.name for f in step.table.cache.fields]
        if step.sharing or step.slicers or step.timelines:  # a cache of its own
            driven = _slicer_write.driven_fields(step.sheet, step.table, step.timelines)
            if any(names[f.field] in driven for f in step.table.filters):
                raise ValueError("the source changed of a pivot table a timeline filters "
                                 "(not captured)")  # fmt: skip
            step = step._replace(own_cache=True)  # its slicers' fields keep their items
        else:
            ((step, refresh),) = _slicers_applied([(step, refresh)], self._package.platform)
        with _all_or_nothing(self._touched(refreshes, [step.to[0]] if step.to else [])):
            out = {key: self._laid(key, step, refresh)}
        self._charts_follow(step)
        return out

    def stale_pivot_caches(self) -> dict[str, StaleSource]:
        """The pivot caches whose source does not hold what their records say, by their part.

        Read over the workbook as edited so far, its pending cells included; a formula's value is
        its cached one. A cache that is missing matches its source, and nothing else: one that
        cannot be compared is there, with the reason (``not_compared``). Dates match
        to the second, numbers to 15 digits, texts whatever their case, which a record does not
        tell; a header shown through a number format is taken as its field's name.

        Returns:
            A :class:`StaleSource` by the cache's part (``PivotCache.part``). Where the source is
            compared and of the same size, :meth:`StaleSource.cells` gives the cells that differ.

        Raises:
            PackageError: The edited package cannot be read back.
            LimitError: A cache's records hold more values than ``ReadLimits.max_cells``.
        """
        with self._package.workbook() as book:
            return _pivot_stale.stale(book, self._reread)

    def _reread(self) -> xlio.Workbook:
        """The workbook as edited by now, for the cells of a stale source.

        Raises:
            ValueError: The package is closed.
        """
        if self._package._book.package._zip.fp is None:
            raise ValueError("the package is closed: a stale source's cells are read while it is "
                             "open")  # fmt: skip
        return self._package.workbook()

    def pivot_formats_dropped(
        self, table: tuple[str, str], definition: xlio.PivotTable
    ) -> dict[tuple[str, str], tuple[tuple[str, ...], ...]]:
        """The formats of pivot tables that :meth:`set_pivot_table` drops with a change.

        Excel drops some of a table's own formats as its fields move, for good (capture
        ``pivot_field_moves``): those naming a field or a data field that leaves, those of single
        label cells whose fields change place; and as a field is grouped or ungrouped, in every
        table on the pivot cache, those naming it (``pivot_regroup``). So too the conditional
        formats of a table's fields that name a field or a data field that leaves, or whose items
        are made anew (``pivot_conditions``). What a change of the source takes is not told: it is
        its refresh that says which fields the source has. Nothing is written.

        Args:
            table: The pivot table, its sheet's name and its own (case aside).
            definition: The table as it should be, as :meth:`set_pivot_table` takes it.

        Returns:
            Each table that loses formats, by its sheet's name and its own, with an entry per
            format, the table's own first, then the conditional formats: the names of the fields
            it names, the values field by its caption (``PivotTable.data_caption``), or none.

        Raises:
            KeyError: No such sheet or pivot table.
            ValueError: A definition :meth:`set_pivot_table` refuses.
        """
        from xlio import _pivot_change

        package = self._package
        first = package._pivot_step(*table, True)
        plan = _pivot_regroup.planned(first.table.cache, definition.cache)
        keys = [(first.sheet, first.table.name), *(first.sharing if plan is not None else ())]
        out = {}
        for key in keys:
            step = package._pivot_step(*key, True)
            data, held, wanted = unprefixed(step.table_data), step.table, definition
            lost: list[Sequence[int]] = []
            if plan is not None:
                data = _pivot_regroup.table_over_both(data, plan)
                fromstring = xml.etree.ElementTree.fromstring
                cache = fromstring(
                    _pivot_regroup.cache_over_both(unprefixed(step.cache_data), plan)
                )
                held = read_pivot_table(fromstring(data), step.part,
                                        read_cache(cache, step.cache, held.cache.id))  # fmt: skip
                lost += _pivot_moves.naming(data, plan.renewed)
                data = _pivot_regroup.renewed(data, plan)
                wanted = (_pivot_regroup.over_both(definition, held, plan) if key == keys[0]
                          else _pivot_regroup.followed(held, plan))  # fmt: skip
            names = [f.name for f in first.table.cache.fields if f.database_field]
            source: dict[str, list[CacheValue]] = {n: [] for n in names}
            if any(not d.name for d in wanted.data_fields):
                for record in first.table.cache.records():
                    for n, value in zip(names, record, strict=False):
                        source[n].append(value)
            wanted = _pivot_change.checked(held, wanted, source)
            lost += _pivot_moves.dropped(data, _pivot_moves.places(held),
                                         _pivot_moves.places(wanted),
                                         _pivot_change.numbered(held, wanted))  # fmt: skip
            if lost:
                out[key] = tuple(
                    tuple(held.data_caption if j < 0 else held.fields[j].name for j in fields)
                    for fields in lost
                )
        return out

    def _changed(
        self,
        step: _PivotStep,
        definition: xlio.PivotTable,
        refresh: PivotRefresh,
        cell: tuple[str, int, int] | None = None,
    ) -> _PivotStep:
        """The step with its table changed to ``definition``."""
        from xlio import _pivot_change
        from xlio._clear import parse_box

        wanted = _pivot_change.checked(step.table, definition, refresh.source)
        own = step.table.filters
        data = _pivot_change.changed(unprefixed(step.table_data), step.table, wanted)
        renamed = self._new_place(step, wanted.name, cell)
        timed = _slicer_write.driven_fields(step.sheet, step.table, step.timelines)
        paged = {p.field for p in wanted.page_fields}
        paged -= {p.field for p in step.table.page_fields}
        for f in wanted.filters:
            name = step.table.fields[f.field].name
            if f.field in paged and name not in timed:
                raise ValueError(f"a {f.filter_type} filter of field {name!r}, which goes to "
                                 "the page fields, where Excel keeps none")  # fmt: skip
        step = _with_table(step, data)._replace(renamed=renamed, to=cell)
        if cell is None and paged:  # room for them above (capture pivot_field_moves)
            box = parse_box(step.table.location.ref)
            need = page_places(step.table)[1] + 2
            step = step._replace(down=max(0, need - box[0]) if box is not None else 0)
        if wanted.filters == own:
            return step
        given = _pivot_filters.checked(wanted.filters, step.table, refresh)
        today = (refresh.refreshed or _fresh.now()).date()
        data = _pivot_filters.given(data, given, step.table, timed, today, step.date1904)
        return _with_table(step, data)

    def _regrouped(
        self,
        table: tuple[str, str],
        definition: xlio.PivotTable,
        refreshes: Mapping[tuple[str, str], PivotRefresh],
        cell: tuple[str, int, int] | None,
        plan: _pivot_regroup.Regrouping,
    ) -> dict[tuple[str, str], str]:
        """Fields of the table's pivot cache grouped or ungrouped, in every table on it."""
        self._whole_cache(refreshes)
        first = self._package._pivot_step(*table, True)
        bases = {g.base for k in plan.added if (g := plan.fields[k].group) is not None}
        for item in first.table.calculated_items:
            if item.field in bases | plan.renewed:
                raise ValueError(f"field {plan.fields[item.field].name!r} with calculated items "
                                 "grouped, which Excel refuses")  # fmt: skip
        fromstring = xml.etree.ElementTree.fromstring

        def read(step: _PivotStep, cache_data: bytes, table_data: bytes) -> _PivotStep:
            held = step.table.cache
            cache = read_cache(fromstring(cache_data), step.cache, held.id)
            cache = dataclasses.replace(cache, _records=held._records)
            before = read_pivot_table(fromstring(table_data), step.part, cache)
            step = step._replace(table=before, cache_data=cache_data, rebuilt=True)
            return _with_table(step, table_data)

        def change(step: _PivotStep, refresh: PivotRefresh) -> _PivotStep:
            data = _pivot_regroup.table_over_both(unprefixed(step.table_data), plan)
            step = read(step, _pivot_regroup.cache_over_both(unprefixed(step.cache_data), plan),
                        data)  # fmt: skip
            step = _with_table(step, _pivot_regroup.renewed(data, plan))
            mine = (step.sheet.casefold(), step.table.name.casefold()) == (
                table[0].casefold(), table[1].casefold())  # fmt: skip
            wanted = (_pivot_regroup.over_both(definition, step.table, plan) if mine
                      else _pivot_regroup.followed(step.table, plan))  # fmt: skip
            step = self._changed(step, wanted, refresh, cell if mine else None)
            added = frozenset(plan.fields[k].name for k in plan.added)
            bare = frozenset(plan.fields[k].name for k in plan.renewed
                             if plan.fields[k].group is None)  # fmt: skip
            step = read(step, _pivot_regroup.cache_after(step.cache_data, plan),
                        _pivot_regroup.table_after(step.table_data, plan))  # fmt: skip
            return step._replace(kept=added | bare, renewed=bare, regroups=True)

        def dated(timeline: xlio.TimelineCache) -> xlio.TimelineCache:
            """A timeline whose dates are grouped or ungrouped: Excel adds a year to its bounds."""
            if timeline.source_name not in over or timeline.bounds is None:
                return timeline
            a, b = timeline.bounds
            return dataclasses.replace(timeline, bounds=(a, b.replace(year=b.year + 1)))

        # as Excel leaves them (capture pivot_grouped_slicers)
        was = first.table.cache.fields
        groups = [plan.fields[k].group for k in plan.added] + [was[k].group for k in plan.gone]
        over = {plan.fields[g.base].name for g in groups if g is not None and g.base is not None}
        return self._edited(
            list(refreshes), refreshes, change, dated=dated,
            dropped=frozenset(was[k].name for k in plan.gone),
            renewed=frozenset(plan.fields[k].name for k in plan.renewed if k < plan.old),
        )  # fmt: skip

    def _edited(
        self,
        tables: Sequence[tuple[str, str]],
        refreshes: Mapping[tuple[str, str], PivotRefresh],
        change: Callable[[_PivotStep, PivotRefresh], _PivotStep] | None = None,
        *,
        changed: xlio.SlicerCache | xlio.TimelineCache | None = None,
        dropped: frozenset[str] = frozenset(),
        renewed: frozenset[str] = frozenset(),
        dated: Callable[[xlio.TimelineCache], xlio.TimelineCache] | None = None,
    ) -> dict[tuple[str, str], str]:
        """Pivot tables of one cache edited over its records, and what their slicers hold.

        ``change`` is made to the step of each of ``tables``; ``changed`` is a slicer's or a
        timeline's cache as the edit leaves it. The slicers of the fields ``dropped`` go, those of
        the fields ``renewed``, whose items are others now, choose them all, and ``dated`` is made
        to each timeline.
        """
        package = self._package
        steps = {key: package._pivot_step(*key, True) for key in refreshes}
        given = {(step.sheet.casefold(), step.table.name.casefold()): key
                 for key, step in steps.items()}  # fmt: skip
        if len({step.cache for step in steps.values()}) > 1:
            raise ValueError("refreshes of tables on two pivot caches: one edit changes one")
        edited = {(s.casefold(), t.casefold()) for s, t in tables}
        for sheet in self._touched(refreshes):
            for p in sheet._pivot_steps:
                if (p.sheet.casefold(), p.table.name.casefold()) in given:
                    raise ValueError(f"pivot table {p.table.name!r} on sheet {p.sheet!r} is "
                                     "changed already: save the package first")  # fmt: skip
        for s, t in tables:
            if (s.casefold(), t.casefold()) not in given:
                package._pivot_step(s, t, True)  # no such table: a KeyError
                raise ValueError(f"pivot table {t!r} on sheet {s!r} needs its refresh")
        if not steps:
            return {}
        first = next(iter(steps.values()))
        here = {(first.sheet, first.table.name), *first.sharing}

        def connects(cache: xlio.SlicerCache) -> bool:
            return any((s.casefold(), t.casefold()) in edited for s, t in cache.tables)

        new_slicer = changed if isinstance(changed, xlio.SlicerCache) else None
        new_timeline = changed if isinstance(changed, xlio.TimelineCache) else None

        def sliced(cache: xlio.SlicerCache) -> xlio.SlicerCache:
            return new_slicer if new_slicer and cache.name == new_slicer.name else cache

        gone = tuple(v for v in first.views if v.source_name in dropped)
        held = tuple(s for s in first.slicers if s not in gone
                     and (connects(s) or sliced(s) is not s))  # fmt: skip
        slicers = tuple(dataclasses.replace(s, items=()) if s.source_name in renewed else sliced(s)
                        for s in held)  # fmt: skip
        spans = first.timelines
        timelines = tuple(new_timeline if new_timeline and t.name == new_timeline.name else t
                          for t in spans)  # fmt: skip
        if dated is not None:
            timelines = tuple(dated(t) for t in timelines)
        added = new_slicer is not None and new_slicer not in slicers
        if new_slicer is not None and added:
            held += (dataclasses.replace(new_slicer, tables=(), items=()),)
            slicers += (new_slicer,)
        if new_timeline is not None and new_timeline not in timelines:
            spans += (dataclasses.replace(new_timeline, tables=(), selection=None),)
            timelines += (new_timeline,)
        # Excel marks a slicer's items anew as another's are chosen, not as its own are, as a
        # timeline's dates are nor as one is added (the kept workbooks of capture pivot_slicers,
        # timeline*; pivot_slicer_edits, add_beside_choice)
        left = frozenset(
            s.name for s in slicers
            if (s is not new_slicer if added else new_timeline is not None or s is new_slicer)
        )  # fmt: skip
        was = next((s for s in first.slicers if new_slicer and s.name == new_slicer.name), None)
        if was is not None and new_slicer is not None and _slicer_write._settings(was, new_slicer):
            left -= {new_slicer.name}  # sorted or marked otherwise: its items laid anew
        for slicer in slicers:
            for s, t in slicer.tables if slicer is not new_slicer else ():
                if (s.casefold(), t.casefold()) not in given and (s, t) in here:
                    raise ValueError(f"pivot table {t!r} on sheet {s!r} needs its refresh too: "
                                     f"the slicer {slicer.name!r} connects them")  # fmt: skip
        merged = _merged(list(refreshes.values()))
        _over_its_records(first.table.cache, merged)
        beside = frozenset((s, t) for s, t in here if (s.casefold(), t.casefold()) not in given)
        group = []
        for key, step in steps.items():
            everything: list[xlio.SlicerCache | xlio.TimelineCache] = [
                *(sliced(s) for s in step.slicers if s not in gone), *timelines, *slicers
            ]  # fmt: skip
            step = step._replace(
                slicers=slicers, timelines=timelines, stored=(held, spans), edits=True,
                marks_left=left,
                driven=_slicer_write.driven_fields(step.sheet, step.table, everything),
            )  # fmt: skip
            if change is not None and (key[0].casefold(), key[1].casefold()) in edited:
                step = change(step, refreshes[key])
            group.append((step, refreshes[key]))
        out: dict[tuple[str, str], str] = {}
        with _all_or_nothing(self._touched(refreshes, [s.to[0] for s, _ in group if s.to])):
            group = _slicers_applied(group, package.platform, beside)
            for k, (key, (step, refresh)) in enumerate(zip(steps, group, strict=True)):
                step = step._replace(cache_refresh=merged, writes_cache=k == 0)
                out[key] = self._laid(key, step, refresh)
            package.sheet(first.sheet)._drop_views(first._replace(gone=gone))
        if change is not None:
            for step, _ in group:
                self._charts_follow(step)
        return out

    def _new_place(
        self, step: _PivotStep, name: str, cell: tuple[str, int, int] | None
    ) -> str | None:
        """The table's new name, or ``None`` for its own, checked with the sheet it goes to."""
        package, old = self._package, step.table.name
        where = step.sheet if cell is None else package.sheet(cell[0]).name
        if cell is not None and (cell[1] < 1 or cell[2] < 1):
            raise ValueError(f"a pivot table at row {cell[1]}, column {cell[2]}")
        if name == old and where == step.sheet:
            return None
        if not name:
            raise ValueError("a pivot table without a name")
        taken = set(package._pivot_room(where).sheet_names)
        if where == step.sheet:
            taken.discard(old.casefold())
        if name.casefold() in taken:
            raise ValueError(f"a pivot table named {name!r} on sheet {where!r} already")
        assert package._reading is not None
        for chart in _pivot_charts(package._reading, step.sheet, old):
            if "chartEx" in chart:
                raise ValueError(f"pivot table {old!r} has a PivotChart ({chart}) of a newer "
                                 "kind, which names it")  # fmt: skip
        return None if name == old else name

    def _charts_follow(self, step: _PivotStep) -> None:
        """The charts that show a table renamed or moved name it, and its cells, as it now is."""
        from xlio._clear import parse_box

        package = self._package
        assert package._reading is not None
        charts = package._shown_by(step.sheet, step.table.name)
        box, own = parse_box(step.table.location.ref), _own_boxes(step.table)
        assert box is not None
        sheet, row, column = step.sheet, box[0], box[1]
        if step.to is not None:
            sheet, (row, column) = package.sheet(step.to[0]).name, step.to[1:]
        whole = (min(b[0] for b in own), box[1], box[2], max(b[3] for b in own))
        name = step.table.name if step.renamed is None else step.renamed
        follow = _Followed(name, step.sheet, sheet, whole, row - box[0], column - box[1])
        for chart in charts:
            package._chart_changes.setdefault(chart, _ChartChanges()).followed = follow

    def _laid(self, key: tuple[str, str], step: _PivotStep, refresh: PivotRefresh) -> str:
        """The table of ``step`` laid out where it stands, or where it moves (``step.to``)."""
        from xlio._clear import parse_box

        sheet = self._package.sheet(key[0])
        if step.to is None:
            return sheet._refresh(step, refresh)
        name, row, column = step.to
        target, own = self._package.sheet(name), _own_boxes(step.table)
        box = own[0]
        ref = _range_ref(row, column, row + box[2] - box[0], column + box[3] - box[1])
        if parse_box(ref) == box and target is sheet:  # where it stands
            return sheet._refresh(step, refresh)
        whole = (min(b[0] for b in own), box[1], box[2], max(b[3] for b in own))  # as one is cut
        along = _pivot_conditions.Carried(whole, row - box[0], column - box[1])
        if target is not sheet and (
            any(sheet._early.get(k) for k in (step.part, ""))
            or any(c.kind == "conditional_formats" and _overlaps(c.box, whole)
                   for c in sheet._clears)
        ):  # fmt: skip
            raise ValueError(f"pivot table {step.table.name!r} moved to another sheet after its "
                             "conditional formats changed: save the package first")  # fmt: skip
        sheet._check_rules(whole, step.table.name)
        target._check_rules(along.to, step.table.name)
        sheet._vacate(step)
        place = dataclasses.replace(step.table.location, ref=ref)
        step = step._replace(table=dataclasses.replace(step.table, location=place), carried=along)
        if target is not sheet:
            step = step._replace(moved=(sheet.part, target.part, target.name))
        left = [*own, *(b for m in step.merges if (b := parse_box(m)) is not None)]
        return target._refresh(step._replace(merges=()), refresh, left if target is sheet else ())

    def set_calculated_fields(
        self,
        calculated_fields: Mapping[str, str],
        refreshes: Mapping[tuple[str, str], PivotRefresh],
        *,
        added_values: Mapping[tuple[str, str], Sequence[xlio.DataField]] | None = None,
    ) -> dict[tuple[str, str], str]:
        """Replace the calculated fields of a pivot cache, and so of every pivot table on it.

        As Excel's Calculated Field dialog adds, modifies and deletes them (capture
        ``pivot_calc_edits``, Excel for Windows). A field kept keeps its place, its formula the one
        given; one added comes after the cache's others, in the order given; one left out goes, with
        its data fields.

        ``refreshes`` are computed over :meth:`xlio.PivotCache.records` with the new formulas, and
        written as :meth:`set_pivot_table` writes them.

        Args:
            calculated_fields: Every calculated field's formula by its name, with or without a
                leading ``=`` (``Amount*2``); none, and the cache has none.
            refreshes: The refresh of every pivot table on the cache, which they tell, by sheet and
                name.
            added_values: The data fields each table gains, after its own, by sheet and name: the
                dialog adds a new field to the values of its own table. ``field`` is the cache
                field's index after the change, ``name`` ``""`` for the one Excel gives
                (``Sum of Twice``). With two data fields or more the values field goes last on the
                columns.

        Returns:
            Each table's new range, by the keys of ``refreshes``.

        Raises:
            KeyError: No such sheet or pivot table.
            ValueError: A name another field has, or an empty name or formula; a table of the
                cache left out, tables of two caches, or ``added_values`` for another; a shape not
                captured (a table left without data fields, a data field leaving a table filtered or
                sorted by values); or what :meth:`set_pivot_table` refuses of the refreshes.
        """
        self._whole_cache(refreshes)
        more = {(s.casefold(), t.casefold()): v for (s, t), v in (added_values or {}).items()}
        if more.keys() - {(s.casefold(), t.casefold()) for s, t in refreshes}:
            raise ValueError("data fields added to a pivot table without a refresh")

        def change(step: _PivotStep, refresh: PivotRefresh) -> _PivotStep:
            data = unprefixed(step.cache_data)
            data, mapping = _pivot_calc_write.cache_with_fields(data, calculated_fields)
            changed = _with_cache(step, data, step.table.calculated_items)
            names = [f.name for f in changed.table.cache.fields]
            key = (step.sheet.casefold(), step.table.name.casefold())
            table = _pivot_calc_write.table_with_fields(
                unprefixed(step.table_data), step.table, mapping, more.get(key, ()), names,
                refresh.source,
            )  # fmt: skip
            return _with_table(changed, table)

        return self._edited(list(refreshes), refreshes, change)

    def set_calculated_items(
        self, refreshes: Mapping[tuple[str, str], PivotRefresh]
    ) -> dict[tuple[str, str], str]:
        """Replace the calculated items of a pivot cache, and so of every pivot table on it.

        As Excel's Calculated Item dialog adds, modifies and deletes them (capture
        ``pivot_calc_edits``, Excel for Windows), and its Solve Order dialog orders them: the items
        are the refreshes' ``calculated_items``, the same in each, where two meet the later one
        computed; none, and the cache has none.

        Args:
            refreshes: The refresh of every pivot table on the cache, which they tell, by sheet and
                name: computed over :meth:`xlio.PivotCache.records` with the new items, each among
                its field's items and shared items, its formula in the form Excel stores.

        Returns:
            Each table's new range, by the keys of ``refreshes``.

        Raises:
            KeyError: No such sheet or pivot table.
            ValueError: Two items of one name on a field, or one without a name or a formula; a
                table of the cache left out, tables of two caches, or refreshes whose items differ;
                what Excel refuses beside a calculated item (:meth:`Sheet.refresh_pivot`); or what
                :meth:`set_pivot_table` refuses of the refreshes.
        """
        self._whole_cache(refreshes)

        def change(step: _PivotStep, refresh: PivotRefresh) -> _PivotStep:
            given = refresh.calculated_items
            data = unprefixed(step.cache_data)
            bare = _pivot_calc_write.cache_with_items(data, (), len(step.table.fields))
            changed = _with_cache(step, bare, given)
            data = _pivot_calc_write.cache_with_items(data, given, len(step.table.fields))
            return changed._replace(cache_data=data)

        return self._edited(list(refreshes), refreshes, change)

    def _whole_cache(self, refreshes: Mapping[tuple[str, str], PivotRefresh]) -> None:
        """Refuse refreshes that are not those of every pivot table on one cache."""
        steps = [self._package._pivot_step(*key, True) for key in refreshes]
        if not steps:
            raise ValueError("no refresh, which tells the pivot cache")
        if len({s.cache for s in steps}) > 1:
            raise ValueError("refreshes of tables on two pivot caches: one edit changes one")
        given = {(s.sheet, s.table.name) for s in steps}
        missing = [key for key in steps[0].sharing if key not in given]
        if missing:
            raise ValueError(f"pivot table {missing[0][1]!r} on sheet {missing[0][0]!r} is on the "
                             "pivot cache and needs its refresh too")  # fmt: skip

    def _cache(self, kind: str, name: str) -> Any:
        """A slicer's or a timeline's cache, by name in any case."""
        package = self._package
        if package._reading is None:
            package._reading = xlio.Workbook(package._book)
        reading = package._reading
        caches = reading.slicer_caches if kind == "slicer" else reading.timeline_caches
        found = next((c for c in caches if c.name.casefold() == name.casefold()), None)
        if found is None:
            raise KeyError(f"no {kind} cache named {name!r}")
        if found.pivot_cache_id is None or getattr(found, "olap", False):
            raise ValueError(f"the {kind} cache {found.name!r} filters no pivot table over a range")
        return found

    def _field_of(
        self,
        cache: xlio.SlicerCache | xlio.TimelineCache,
        refreshes: Mapping[tuple[str, str], PivotRefresh],
    ) -> xlio.CacheField:
        for key in refreshes:
            table = self._package._pivot_step(*key, True).table
            if table.cache.pivot_cache_id != cache.pivot_cache_id:
                raise ValueError(f"pivot table {key[1]!r} on sheet {key[0]!r} is on another pivot "
                                 f"cache than {cache.name!r}")  # fmt: skip
            found = next((f for f in table.cache.fields if f.name == cache.source_name), None)
            if found is not None:
                return found
        raise ValueError(f"{cache.name!r} needs the refreshes of the pivot tables it filters")

    def set_slicer_items(
        self,
        cache: str,
        items: Sequence[CacheValue] | None,
        refreshes: Mapping[tuple[str, str], PivotRefresh],
    ) -> dict[tuple[str, str], str]:
        """Choose a slicer's items, with the pivot tables it filters.

        As a click in the slicer does (capture ``pivot_slicers``): the tables show the items
        chosen, and the slicers beside it mark anew which of their items have no data. The choice is
        the slicer cache's, and so every slicer's that shows it. A page field with one item chosen
        of its own shows the slicer's items instead.

        ``refreshes`` are computed over :meth:`xlio.PivotCache.records` with the choice, the other
        items of the field hidden, and written as :meth:`set_pivot_table` writes them.

        Args:
            cache: The slicer cache's name (``Slicer_Region``: ``Slicer.cache``), case
                aside.
            items: The items chosen, one at least, by value (a text in any case); ``None`` for all.
            refreshes: The refreshes of the tables the slicer filters
                (``SlicerCache.tables``) and of those another slicer connects them with, by
                sheet and name.

        Returns:
            Each table's new range, by the keys of ``refreshes``.

        Raises:
            KeyError: No such slicer cache or pivot table.
            ValueError: No item chosen, or one the field lacks; a slicer on no pivot table; or what
                :meth:`set_pivot_table` refuses of the refreshes.
        """
        found: xlio.SlicerCache = self._cache("slicer", cache)
        if not found.tables:
            raise ValueError(f"the slicer {found.name!r} filters no pivot table")
        field = self._field_of(found, refreshes)
        values = [identity(v) for v in field_items(field)]
        if items is None:
            chosen = set(values)
        else:
            chosen = {identity(v) for v in items}
            lacking = [v for v in items if identity(v) not in values]
            if lacking or not chosen:
                raise ValueError(
                    f"field {field.name!r} has no item {lacking[0]!r}" if lacking
                    else "a slicer with no item chosen: None chooses all"
                )  # fmt: skip
        new = dataclasses.replace(found, items=tuple(
            dataclasses.replace(i, selected=i.index < len(values) and values[i.index] in chosen)
            for i in found.items
        ))  # fmt: skip
        return self._edited(found.tables, _unpaged(refreshes, found, self._package), changed=new)

    def set_slicer_cache(
        self, definition: xlio.SlicerCache, refreshes: Mapping[tuple[str, str], PivotRefresh]
    ) -> dict[tuple[str, str], str]:
        """Change what the Slicer Settings dialog sets of a slicer's cache, its items laid anew.

        As the dialog does (capture ``pivot_slicer_settings``), for every slicer that shows the
        cache. The items chosen stay chosen.

        Args:
            definition: The cache as the reader gives it (``xlio.Workbook.slicer_caches``), with
                what changes replaced: ``sort_order``, ``custom_list_sort``, ``cross_filter``,
                ``hide_items_with_no_data`` and ``show_missing``.
            refreshes: The refreshes of the tables it filters, as :meth:`set_slicer_items` takes
                them, computed with the choice as it is.

        Returns:
            Each table's new range, by the keys of ``refreshes``.

        Raises:
            KeyError: No such slicer cache.
            ValueError: Another attribute changed than these; items without data hidden but not
                marked (``cross_filter="none"``), which Excel does not keep; a slicer on no pivot
                table; or what :meth:`set_slicer_items` refuses of the refreshes.
        """
        found: xlio.SlicerCache = self._cache("slicer", definition.name)
        same = dataclasses.replace(
            definition, sort_order=found.sort_order, cross_filter=found.cross_filter,
            show_missing=found.show_missing, unparsed=found.unparsed,
            custom_list_sort=found.custom_list_sort,
            hide_items_with_no_data=found.hide_items_with_no_data,
        )  # fmt: skip
        if same != found:
            raise ValueError(f"the slicer cache {found.name!r} changed in more than its settings")
        if definition.hide_items_with_no_data and definition.cross_filter == "none":
            raise ValueError("a slicer hiding the items without data, which it does not mark")
        if not found.tables:
            raise ValueError(f"the slicer {found.name!r} filters no pivot table")
        self._field_of(found, refreshes)
        return self._edited(found.tables, _unpaged(refreshes, found, self._package),
                            changed=definition)  # fmt: skip

    def set_timeline_selection(
        self,
        cache: str,
        selection: tuple[datetime.datetime, datetime.datetime] | None,
        refreshes: Mapping[tuple[str, str], PivotRefresh],
    ) -> dict[tuple[str, str], str]:
        """Choose a timeline's dates, with the pivot tables it filters.

        As dragging in the timeline does (capture ``pivot_slicers``, cases ``timeline*``): each
        table keeps the records of the days from the first to the last through a date filter of its
        own. The slicers beside it keep their marks of items without data, as in Excel, until the
        next refresh. The dates are the timeline cache's, and so every timeline's that shows it.

        Args:
            cache: The timeline cache's name (``NativeTimeline_Date``), case aside.
            selection: The first day and the last, both kept, or ``None`` for every date.
            refreshes: The refreshes of the tables the timeline filters
                (``TimelineCache.tables``) and of those a slicer connects them with, by
                sheet and name, computed as :meth:`set_slicer_items` says.

        Returns:
            Each table's new range, by the keys of ``refreshes``.

        Raises:
            KeyError: No such timeline cache or pivot table.
            ValueError: A last day before the first; a timeline on no pivot table; or what
                :meth:`set_pivot_table` refuses of the refreshes.
        """
        found: xlio.TimelineCache = self._cache("timeline", cache)
        if not found.tables:
            raise ValueError(f"the timeline {found.name!r} filters no pivot table")
        self._field_of(found, refreshes)
        if selection is not None:
            first, last = (datetime.datetime(d.year, d.month, d.day) for d in selection)
            if last < first:
                raise ValueError(f"a timeline's dates from {first:%Y-%m-%d} back to "
                                 f"{last:%Y-%m-%d}")  # fmt: skip
            selection = (first, last)
        new = dataclasses.replace(
            found,
            selection=selection,
            filter_type="unknown" if selection is None else "dateBetween",
        )
        return self._edited(found.tables, refreshes, changed=new)

    def set_slicer_tables(
        self,
        cache: str,
        tables: Sequence[tuple[str, str]],
        refreshes: Mapping[tuple[str, str], PivotRefresh] | None = None,
    ) -> dict[tuple[str, str], str]:
        """Connect a slicer to the pivot tables given, and to no other.

        As its Report Connections dialog does (capture ``pivot_slicer_edits``, Excel for Windows).
        A table newly connected shows the slicer's items. One no longer connected keeps them where
        the field is on its rows, its columns or its page area, and shows every record again where
        it is on none of them. The slicer's own marks stay until the next refresh.

        Args:
            cache: The slicer cache's name, case aside.
            tables: The pivot tables it filters from now on, each its sheet's name and its own, on
                the slicer's pivot cache; none, and it filters nothing.
            refreshes: The refresh of each table newly connected and of each no longer connected
                whose field is on no axis, and of those another slicer connects them with, computed
                as :meth:`set_slicer_items` says.

        Returns:
            Each refreshed table's new range, by the keys of ``refreshes``.

        Raises:
            KeyError: No such slicer cache or pivot table.
            ValueError: A table on another pivot cache, or one with another slicer on the field
                (Excel makes one slicer of the two: not modeled yet); a refresh left out; or what
                :meth:`set_slicer_items` refuses of them.
        """
        return self._retabled(self._cache("slicer", cache), tables, refreshes or {})

    def set_timeline_tables(
        self,
        cache: str,
        tables: Sequence[tuple[str, str]],
        refreshes: Mapping[tuple[str, str], PivotRefresh] | None = None,
    ) -> dict[tuple[str, str], str]:
        """Connect a timeline to the pivot tables given, and to no other.

        As :meth:`set_slicer_tables` does a slicer. A table no longer connected keeps the date
        filter, which applies while the field is on one of its axes.

        Args:
            cache: The timeline cache's name, case aside.
            tables: The pivot tables it filters from now on.
            refreshes: The refreshes, as :meth:`set_slicer_tables` needs them.

        Returns:
            Each refreshed table's new range, by the keys of ``refreshes``.

        Raises:
            KeyError: No such timeline cache or pivot table.
            ValueError: As :meth:`set_slicer_tables`.
        """
        return self._retabled(self._cache("timeline", cache), tables, refreshes or {})

    def _retabled(
        self,
        found: xlio.SlicerCache | xlio.TimelineCache,
        tables: Sequence[tuple[str, str]],
        refreshes: Mapping[tuple[str, str], PivotRefresh],
        removing: str | None = None,
    ) -> dict[tuple[str, str], str]:
        """A cache's pivot tables replaced, the tables that change by it refreshed."""
        package = self._package

        def low(key: tuple[str, str]) -> tuple[str, str]:
            return key[0].casefold(), key[1].casefold()

        removed = {low((r.sheet, r.table.name)) for sheet in package._sheets.values()
                   for r in sheet._pivot_removes}  # fmt: skip
        if removed & {low(k) for k in tables}:
            key = next(k for k in tables if low(k) in removed)
            raise KeyError(f"no pivot table named {key[1]!r} on sheet {key[0]!r}")
        connected = [k for k in found.tables if low(k) not in removed]  # what this edit left
        had, wanted = {low(k) for k in connected}, {low(k) for k in tables}
        steps = {low(k): package._pivot_step(*k, True) for k in (*tables, *connected)}
        named = []
        for key in wanted:
            step = steps[key]
            if step.table.cache.pivot_cache_id != found.pivot_cache_id:
                raise ValueError(f"pivot table {step.table.name!r} on sheet {step.sheet!r} is on "
                                 f"another pivot cache than {found.name!r}")  # fmt: skip
            named.append((step.sheet, step.table.name))
        others = package._reading.slicer_caches if package._reading is not None else ()
        if isinstance(found, xlio.TimelineCache):
            others = ()
        for other in others:
            both = [k for k in other.tables if low(k) in wanted - had]
            if other.name != found.name and other.source_name == found.source_name and both:
                raise ValueError(f"pivot table {both[0][1]!r} on sheet {both[0][0]!r} has the "
                                 f"slicer {other.name!r} on the field already (Excel makes one of "
                                 "the two: not modeled yet)")  # fmt: skip
        given = {low(k) for k in refreshes}
        changed = [steps[k] for k in wanted - had]
        for key in had - wanted:
            table = steps[key].table
            field = next((f for f in table.fields if f.name == found.source_name), None)
            if key in given or field is None or field.axis is None:
                changed.append(steps[key])
        for step in changed:
            if removing is not None and low((step.sheet, step.table.name)) not in given:
                raise ValueError(
                    f"pivot table {step.table.name!r} on sheet {step.sheet!r} needs its refresh: "
                    f"it shows every record again once the {removing} goes (to remove the table "
                    f"in this edit too, remove it first, then the {removing})")  # fmt: skip
        order = {low(k): n for n, k in enumerate((*connected, *tables))}
        new = dataclasses.replace(found, tables=tuple(sorted(named, key=lambda k: order[low(k)])))
        if not changed:
            if refreshes:
                raise ValueError(f"refreshes of pivot tables {found.name!r} does not change")
            package._cache_edits.append((found, new))
            return {}
        return self._edited([(s.sheet, s.table.name) for s in changed], refreshes, changed=new)

    def create_sheet(
        self,
        name: str | None = None,
        *,
        position: int | None = None,
        sheet_format: SheetFormat | None = None,
    ) -> Sheet:
        r"""Add an empty worksheet; returns its :class:`Sheet`, to write its cells.

        Args:
            name: The sheet's name; ``None`` takes Excel's: the first ``SheetN`` no sheet has
                (``Sheet2`` beside ``Sheet1`` and ``Sheet3``; capture ``book_ops``).
            position: Where it goes; ``None`` puts it before the active sheet, where Excel's
                ``Worksheets.Add`` puts it (both platforms).
            sheet_format: The sheet's defaults (``sheetFormatPr``), the fields given only: Excel
                writes its platform's own, measured from the Normal style's font (Calibri 11:
                ``SheetFormat(default_row_height=15, descent=0.25)`` on Windows,
                ``SheetFormat(base_column_width=10, default_row_height=15, descent=0.2)`` on
                the Mac; capture ``book_ops``), which the caller measures. ``None`` copies the
                default row height, base width and descent of the first worksheet whose
                default height is not set by hand: what the Excel that last saved the file
                would write, which may be the other platform's.

        The sheet is neither active nor selected. Its part is the one Excel writes for a new
        sheet: no cells, one sheet view, the defaults, Excel's page margins.

        Raises:
            ValueError: A name Excel refuses (empty, past 31 characters, ``[]:*?/\\``, an
                apostrophe at either end, ``History``, or one a sheet has, in any case), a
                position past the end, or a ``sheet_format`` without ``default_row_height``.
        """
        model = self._edit.model
        if position is None:
            at = model.sheets.index(model.active) if model.active is not None else 0
        else:
            listed = self._listed()
            if not 0 <= position <= len(listed):
                raise ValueError(f"no position {position} for a sheet")
            at = (
                model.sheets.index(listed[position])
                if position < len(listed)
                else len(model.sheets)
            )
        if sheet_format is not None:
            new_format(sheet_format)  # refused before anything is made
        part = self._edit.apply(AddSheet(name, at, sheet_format))
        made = next(n for n, p, _ in self._edit.sheets() if p == part)
        return self._package.sheet(made)

    def move_sheet(self, name: str, position: int) -> None:
        """Move sheet ``name`` to ``position``, counted among the sheets as they end up.

        Raises:
            KeyError: No sheet is named ``name``.
            ValueError: A position past the end.
        """
        model = self._edit.model
        sheet = model.find(name)
        others = [s for s in self._listed() if s is not sheet]
        if not 0 <= position <= len(others):
            raise ValueError(f"no position {position} for a sheet")
        rest = [s for s in model.sheets if s is not sheet]
        at = rest.index(others[position]) if position < len(others) else len(rest)
        self._edit.apply(MoveSheet(name, at))

    def set_sheet_state(self, name: str, state: SheetStateValue) -> None:
        """Show sheet ``name``, or hide it (``"hidden"`` or ``"veryHidden"``).

        Hiding the active sheet makes the next visible sheet active, or the one before it past
        the last (capture ``book_ops``, both platforms). A sheet hidden while selected with
        others stays selected, as Excel for Windows keeps it.

        Raises:
            KeyError: No sheet is named ``name``.
            ValueError: Hiding the last visible sheet, which Excel refuses.
        """
        if state not in ("visible", "hidden", "veryHidden"):
            raise ValueError(f"not a sheet state: {state!r}")
        self._edit.apply(SheetState(name, state))

    def set_active_sheet(self, name: str) -> None:
        """Make sheet ``name`` the active sheet, and the only one selected.

        Raises:
            KeyError: No sheet is named ``name``.
            ValueError: The sheet is hidden.
        """
        self._edit.apply(Activate(name))

    def select_sheets(self, names: Sequence[str]) -> None:
        """Select sheets ``names`` together, as Excel's ``Sheets(Array(...)).Select`` does.

        The active sheet stays active if it is among them; otherwise the first of them as given
        becomes active (``["Three", "Two"]`` makes ``Three`` active; capture ``book_ops``, Excel
        for Windows).

        Raises:
            KeyError: A sheet the workbook lacks.
            ValueError: No sheet, one given twice, or a hidden one.
        """
        if isinstance(names, str):
            raise ValueError("give a list of sheet names, not one name")
        self._edit.apply(SelectSheets(tuple(names)))

    def set_name(
        self, name: str, formula: str, *, sheet: str | None = None, comment: str | None = None
    ) -> None:
        """Define a name, or change the formula of one defined, as Excel's ``Names.Add`` does.

        Args:
            name: The name. One the scope holds in another case is replaced, and takes this
                case (captured). ``Print_Area`` and ``Print_Titles`` need ``sheet``.
            formula: What it refers to, in file form, without ``=``: ``"Sheet1!$A$1"``,
                ``"0.05"``.
            sheet: The sheet whose name it is; ``None`` for the workbook's.
            comment: The name's comment (Name Manager's Comment); ``None`` keeps the comment a
                name has, as Excel's ``Names.Add`` keeps it, or gives a new name none. Written
                as Excel for Windows writes it: a ``comment`` attribute after ``name``, a line
                break as ``_x000a_`` (``tests/captures/windows/name_comment.tsv``).

        Raises:
            KeyError: A sheet the workbook lacks.
            ValueError: A name Excel refuses (one that reads as a cell, ``R``, ``C``, ``TRUE``,
                one starting with a digit or holding a space, among others; capture
                ``book_ops``, both platforms), or a formula starting with ``=``.
        """
        if formula.startswith("="):
            raise ValueError("give the formula as the file stores it, without '='")
        self._edit.apply(SetName(name, formula, sheet, comment))

    def set_protection(self, protection: WorkbookProtection | None) -> None:
        """Protect the workbook's structure or windows, or (``None``) unprotect it.

        Written as Excel writes ``workbookProtection`` (capture ``protect``, alike on both
        platforms): the password's hash with the ``workbook`` prefix (:func:`xlio.password_hash`
        gives Excel's form), then ``lockStructure`` and ``lockWindows`` where set, before the
        workbook's views.

        Args:
            protection: The protection, or ``None`` to remove the workbook's.
        """
        element = None if protection is None else workbook_element(protection, "{p}")
        self._edit.apply(Protect(element))

    def remove_name(self, name: str, *, sheet: str | None = None) -> None:
        """Remove a defined name of ``sheet`` (``None``: of the workbook), in any case.

        Raises:
            KeyError: The scope holds no such name, or a sheet the workbook lacks.
        """
        self._edit.apply(DeleteName(name, sheet))


@contextmanager
def open(  # noqa: A001 (as xlio.open)
    source: str | os.PathLike[str] | BinaryIO,
    *,
    limits: ReadLimits | None = None,
    platform: object = None,
    builtin_formats: Mapping[int, str] | None = None,
) -> Iterator[Package]:
    """Open a workbook for editing: ``with xlio.edit.open(path) as package: ...``.

    The source is read as :func:`xlio.open` reads it, under ``limits``. Leaving the block
    releases it without saving; save with :meth:`Package.save` inside the block.

    Args:
        source: A path, or a binary file open for reading.
        limits: What reading may cost.
        platform: Which Excel's rules the edit follows where the platforms write differently:
            ``"windows"``, ``"mac"``, or an object whose ``name`` is one of them (such as
            ``xlformat.Platform.MAC``); ``None`` (the default) is ``"windows"``. One platform
            for the whole edit. It decides a note's font, fill and box (:meth:`Sheet.set_note`,
            capture ``add_parts``); the fonts of a built-in cell style the workbook lacks
            (:meth:`Styles.style_format`, captures ``cell_styles`` and ``cell_style_defs``); and
            whether hiding the active sheet when it is the first tab shown also scrolls the tabs
            (``firstSheet``), as Excel for Windows does and Excel for Mac does not (capture
            ``book_ops``).
        builtin_formats: The codes to write beside the currency formats' ids (5 to 8 and 41 to
            44), by id, as Excel writes those of the region it runs in: a mapping of ids to
            the codes Excel shows for them there. Germany's for a typed amount, whole and with
            cents, are ``{6: "#,##0 €;[Red]-#,##0 €", 8: "#,##0.00 €;[Red]-#,##0.00 €"}``. An id
            not given has en-US's code, as all have without a mapping. A code is written as
            Excel spells it in a file, given so or as Excel shows it (``#,##0 €``). **A code in a
            file wins for every later viewer**, whatever their region: they see that currency in
            that layout, with their own separators. Where the workbook has another code beside an id
            this edit uses, that code takes a custom id (from 164), and the cell formats, cell
            styles and pivot tables that name the id go with it, as Excel does: the cells there
            keep their look (captures ``currency_ids_de`` and ``currency_ids_en``, both
            platforms).

    Raises:
        xlio.PackageError: The source is refused.
        TypeError: ``builtin_formats`` is no mapping, or one of its codes no text.
        ValueError: ``platform`` is not ``None``, ``"mac"`` or ``"windows"``, nor has such a name,
            or ``builtin_formats`` gives another id than those, or an empty code.
    """
    package = Package(source, limits, platform=_which(platform), builtin_formats=builtin_formats)
    try:
        yield package
    finally:
        package.close()


def _currency_codes(given: Mapping[int, str] | None) -> dict[int, str]:
    """The code written beside each currency format's id: those ``given``, else en-US's."""
    if given is None:
        return dict(RECORDED_FORMATS)
    if not isinstance(given, Mapping):
        raise TypeError(f"builtin_formats must be a mapping of ids to codes: {given!r}")
    for number, code in given.items():
        if type(number) is not int or number not in RECORDED_FORMATS:
            raise ValueError(
                f"builtin_formats takes the ids {', '.join(map(str, RECORDED_FORMATS))}, beside "
                f"which Excel writes a code: {number!r}"
            )
        if not isinstance(code, str):
            raise TypeError(f"builtin_formats[{number}] must be a text: {code!r}")
        if not code:
            raise ValueError(f"builtin_formats[{number}] is empty")
    return {**RECORDED_FORMATS, **{n: as_stored(code) for n, code in given.items()}}


# A remembered write -----------------------------------------------------------------------------

_generation = 0
"""Counts the calls that may change an edit, any package's: a write is given again only while
no such call has been made since it was written (``Package.save_to``)."""

_CHECK = False
"""Set by the tests: what an edit takes from memory (a write given again, a pivot source taken as
kept) is also worked out afresh and compared."""

_READ_ONLY: dict[type, frozenset[str]] = {
    Styles: frozenset({"first_identical", "data", "differential"}),
    Workbook: frozenset({"stale_pivot_caches", "pivot_formats_dropped"}),
    Package: frozenset({"sheet", "chart", "exists", "read", "relationships", "free_name", "save_to",
                        "save", "workbook", "close"}),
}  # fmt: skip
"""The public methods that change no edit; every other public method counts as a change."""


def _length(out: io.BytesIO) -> int:
    with out.getbuffer() as view:
        return view.nbytes


_CELL_STATE = frozenset({"name", "part", "_cells", "_cached", "_marks", "_book", "_package",
                         "_edit_platform"})  # fmt: skip
"""A sheet's fields that are no change but its cells' (and the package's links to it)."""


def _pivot_cache(book: xlio.Workbook, part: str) -> xlio.PivotCache:
    return book._pivot_cache(part)


def _changed() -> None:
    """Count a change (``_generation``)."""
    global _generation
    _generation += 1


def _counted(method: Callable[..., Any]) -> Callable[..., Any]:
    @functools.wraps(method)
    def call(*args: Any, **kwargs: Any) -> Any:
        _changed()
        return method(*args, **kwargs)

    return call


for _class in (Styles, Sheet, Workbook, Package, Chart):
    for _name, _method in list(vars(_class).items()):
        if (
            not _name.startswith("_")
            and inspect.isfunction(_method)
            and _name not in _READ_ONLY.get(_class, frozenset())
        ):
            setattr(_class, _name, _counted(_method))
