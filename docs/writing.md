# What `patch` changes, keeps and refuses

{func}`xlio.patch` writes cell values and formulas into an existing workbook and leaves the rest of
the file as it was. This page states what that means exactly; `tests/test_preserve.py` checks it
on workbooks Excel saved, and the captures named below check what Excel does with the result.

## What it keeps

Every part it does not edit is stored exactly as it was: the same compressed bytes, compression
method and checksum, in the same order in the package. The test patches a value, a formula and a
text into workbooks Excel saved that hold, between them: pictures (PNG and SVG, over cells and in
them), a chart, a text box, notes, threaded comments and their persons, rich values and
`metadata.xml`, tables, conditional formats in both forms (with Excel 2010's extension), data
validation in both forms, sparklines, a dynamic array, an in-cell checkbox, a form-control button,
the calculation chain, a VBA project (an `.xlsm` saved by Excel for Windows), pivot tables and a
slicer. Parts `patch` never writes are copied the same way, as stored bytes, external links and
custom XML among them; no Excel-saved sample of those two is tested yet.

`patch` computes nothing. The cached results of formulas it is not given stay as Excel saved them,
even where an edit makes them stale; `cached=` is how a caller that computes them (xlrecalc) writes
them back, and `full_calc_on_load` asks Excel to recalculate every formula when it opens the file.

## What it changes

In each sheet it edits:

- the edited cells: a value, a formula with the cached result given, or both;
- a row element added for a cell in a row the sheet did not have, with the sheet's
  `x14ac:dyDescent` (its `<sheetFormatPr>`'s), as Excel writes it on every row;
- a row element dropped when the edits leave it with no cell and no attribute of its own, as
  Excel's save drops it;
- the `spans` hint dropped from each row whose cells change, since the edit may make it wrong;
- `<dimension>` kept current, as Excel's save writes it: widened to hold the cells added,
  narrowed when the edits empty the last cells (the sheet is then read once more), `A1` for a
  sheet left empty (`tests/captures/windows/sheet_extent.tsv`).

Everything else in the sheet stays as written.

Text goes to the shared strings, as Excel writes it (capture `string_apply`): a text the part
holds as a plain string, in the same case, is reused, and any other is appended; `count` and
`uniqueCount` follow. The part is copied as stored but for those, so its entries, rich text and
phonetic runs included, keep their bytes; a workbook without shared strings gains the part, its
relationship and its content type. A string no cell refers to any more is kept: Excel drops it,
renumbering the rest, when it next saves the file. The text an array formula fills (`fills=`)
is written as Excel writes it: a formula's cached string (`t="str"`, the text in `<v>`), the
shared strings untouched (capture `spill_text`, both platforms).

The calculation chain loses the entry of each cell whose formula an edit replaces with a
constant or empties, the entry passing its `l` and `i` to the next, and goes, with its
relationship and content type, when no entry is left, as Excel's save does
(`tests/captures/windows/calc_chain.tsv`). A formula rewritten as another formula keeps its entry
where it was; Excel moves it to the front as it recalculates.

In the workbook part, with `full_calc_on_load=True` (the default): `fullCalcOnLoad="1"` on
`<calcPr>`, and nothing else. With `full_calc_on_load=False` the part is kept byte for byte.

Only when asked:

- `drop_calc_chain=True` removes the calculation chain, its relationship and content type;
- an error kept in a rich value (the newer errors, `ErrorCode("#VALUE!", 1)` and the like) adds
  or extends `xl/metadata.xml` and the `xl/richData/` parts; Excel opens such files without a
  repair and shows each error, on both platforms (capture `rich_write`);
- `recalculate=` marks the listed formula cells (`ca="1"`, and `aca="1"` on an array formula's
  master); Excel opens a file so marked on both platforms (capture `recalc_marks`);
- `fills=` writes the constants an array formula spills into, and `translate=` gives the cells of
  a shared formula whose master is edited their own formula text;
- `CellEdit(number_format=...)` merges a number format into an edited cell's own format, as
  Excel's Format Cells does (capture `style_apply`): only the number format changes, and an
  identical cell format the workbook holds is reused, else one is appended to `styles.xml`;
- `calculated_formulas=` makes a table column a calculated column, as Excel records one when a
  formula typed into the column fills it (captures `table_calc` and `table_dxf`, both
  platforms): the column's `calculatedColumnFormula` (the table's first data row's form) and a
  `dataDxfId` naming a new differential format with the typed cell's number format
  ({class}`xlio.CalculatedColumn`). Only that `<tableColumn>` element of the table part
  changes. The cells are the caller's: Excel fills the column's data rows and gives those
  without a number format the typed cell's. Excel opens a file so written on both platforms
  and fills a row a person adds to the table (capture `table_grow`).

## What it refuses

`patch` raises before writing anything, and the target is left as it was, when:

- the source is one {func}`xlio.open` refuses (not a package, encrypted, a DTD, past the limits
  given), or a binary workbook (`.xlsb`), which `xlio.open` reads;
- a sheet it must rewrite has two conditional-formatting extensions, which Excel refuses (capture
  `cf_ext_twice`), or has no `sheetData`, or a part it must rewrite is not UTF-8;
- `metadata.xml` cannot be extended for a rich-value error (another namespace bound to its
  prefix, or a future-metadata block it cannot add to);
- a sheet named in the edits does not exist (`KeyError`), or a value is not a
  {data}`xlio.CellValue` (`TypeError`);
- a table or column `calculated_formulas=` names does not exist, or a formula there starts with
  `=` (`ValueError`).

## What `xlio.edit` keeps as given

`xlio.edit`, the editing layer, writes through the same part layer as `patch`, and what this page
says of `patch` holds for its cells. Four more of its writers keep what Excel would rewrite:

A picture added by {meth}`xlio.edit.Sheet.add_picture` is stored exactly as given. Excel does not
always do so: a picture its Insert Picture dialog marks for print (`cstate="print"`, which xlio
writes only when asked) it may store re-encoded. Excel marks a picture shown at 220.5 ppi or more,
its pixels over the size it is shown at, across or down: Excel for Windows shows a picture at its
file's resolution, and Excel for Mac at a size in whole points, rounded down, so that on the Mac a
picture's pixel size counts as well as its resolution (a 40 x 20 px PNG of 206 dpi is marked, a
600 x 300 px PNG of 219.99 dpi is not). Excel stores a marked picture resampled to about 220 ppi,
as a JPEG or a smaller PNG, where that is smaller than the file given, and as given otherwise, so
whether it is re-encoded depends on the image's content (captures `picture_routes`,
`picture_marks`, `picture_bands` and `picture_edges`). xlio does not re-encode images (it would
need an image library), so such a picture's bytes differ from what Excel would store, and the file
may be larger than Excel's.

Records {class}`xlio.edit.Styles` adds to `styles.xml` are appended: a cell format, font or fill
no cell uses any more is kept, and a named style's records added to the workbook go at the end of
their lists, where Excel's save drops the unused records and lists a newly added style's format
first after Normal's, renumbering the rest (captures `style_apply` and `cell_styles`). Every
cell's format is Excel's; the records' indexes may differ until Excel next saves the file.

A chart that shows a pivot table {meth}`xlio.edit.Sheet.remove_pivot_table` removes becomes a
plain chart. Excel decides its form by the caches the chart's file holds (capture
`pivot_chart_unlink`). With caches, as in every file Excel saved, the series hold their names,
category labels and values as literals, without their number format, and xlio writes them so.
Excel for Mac writes `Series1`, `Series2` and categories numbered from 1 instead for a chart on
the table's own sheet, unless the workbook opened on another sheet that holds a chart of the
table; the sheet a workbook opens on is no argument of the edit, so xlio writes the names and
labels on both platforms. Without caches, Excel writes the references the series held or numbered
literals, again by the sheet the workbook opened on; xlio keeps the references, which lose
nothing.

A chart that shows a pivot table {meth}`xlio.edit.Workbook.set_pivot_table` renames or moves follows
it (capture `pivot_chart_moved`). Excel also writes the name of the file it saves into the chart's
`pivotSource`; xlio, which may save to a stream, keeps the name there, and
{meth}`xlio.edit.Chart.set_pivot_source` sets it.

## Results that go stale

An edit can leave the cached results of other formulas wrong until something recalculates them.
xlio does not; xlrecalc computes them and writes them back through `patch`'s `cached=`, and
`full_calc_on_load` leaves it to Excel when the file is next opened.
