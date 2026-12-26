# xlio

**xlio is an internal package of the sheetmill project.** It reads xlsx files as Excel reads
them and changes their cells without disturbing anything else. It was extracted from
[xlrecalc](https://github.com/sheetmill/xlrecalc), whose own reader and writer it began as, to be
shared by the sheetmill packages. It is not intended for direct use: its API, its editing layer
`xlio.edit` included, may change in any minor release without the deprecation period the public
sheetmill packages give. A patch release keeps the API: it fixes bugs, or makes xlio faster with
every result unchanged. If you depend on xlio anyway, pin a minor version (for example
`xlio==0.12.*`).

It is written in pure Python with the standard library only; this documentation covers its
public names.

Which Excel it follows: `read_csv` reads a CSV file as Excel for Windows opens it, unless it is
given `platform="mac"`, which reads it as Excel for Mac does; `read_fixed_width` reads fixed-width
text as Excel opens it, the same on both platforms. Both rest on results captured from Excel under
Microsoft 365. `xlio.edit.open` writes as Excel for Windows writes where the platforms differ (a
note's font, fill and box, a built-in cell style's fonts, the tabs' scroll when the active first
sheet is hidden), and as Excel for Mac writes with `platform="mac"`. The readings of xlsx files
(`open`, `check`) take no platform: they were captured from Excel 16 for Mac, and most are not yet
verified on Windows. Those captured on both platforms gave the same results: error values (each
error's text and `ERROR.TYPE`), how a conditional format's base rule joins its extension rule, the
refusal of a sheet with two conditional-formatting extensions, and where a group shape's members are
drawn (but for a group with a zero child extent, which xlio leaves unplaced). A cell font's size is
read as Excel for Windows holds it, not yet verified on the Mac. The files `patch` writes with the
newer errors and with formulas marked for recalculation open in Excel on both platforms without a
repair.

## What it covers

- `open` reads a workbook lazily: its sheets' cells (values typed as Excel reads them, formulas,
  rich values behind the cells), styles and theme, tables, pivot tables with their caches and
  records, slicers and timelines, conditional formats, views, print settings, protection,
  calculation settings, the drawing (pictures with their outline and effects, shapes and connectors
  with their geometry, fill, outline, arrowheads, shadow, text and theme style, charts' frames,
  SmartArt with the drawing Excel saves beside it, group shapes with their members, each with its
  box in its group's), form controls (both copies: the VML shape and the control's properties),
  notes and threaded comments, charts (their groups, series with the data they read and its caches,
  axes, titles, legend, trendlines, error bars, colors and markers, each setting the file leaves out
  given as Excel shows it), and every element it does not model, listed. A binary workbook
  (`.xlsb`) is read as the xlsx file of the same workbook, checked against pairs Excel saved on both
  platforms; `patch` and `xlio.edit` refuse it. `check` tells whether
  Excel would open a file without a repair,
  chart parts aside, which it does not read.
- `patch` changes cells, cached results and array fills, as Excel's save writes them: text goes to
  the shared strings, each error is written as Excel writes it (the newer ones as `#VALUE!` with a
  rich value), an edited sheet's `<dimension>` is kept current and rows its edits empty are
  dropped, and the calculation chain loses the entries of formulas an edit removes. It can mark
  formula cells for Excel to recalculate (`recalculate=`), give an edited cell a number format,
  make a table column a calculated column (`calculated_formulas=`), and ask Excel to recalculate
  every formula on opening; every other part is copied byte for byte.
- `xlio.edit`, an editing layer over xlio's reading and writing, internal like the rest of xlio,
  opens a workbook for editing and writes each change as Excel writes it:
  - cells, their formats (`Change`) and named cell styles;
  - columns, rows, merges and a sheet's defaults;
  - sheets and defined names (`Workbook`);
  - hyperlinks, tables (and their calculated columns), conditional formats, data validation,
    sparklines, notes, threaded comments, replies and pictures added;
  - a range's hyperlinks, notes, conditional formats and data validation cleared;
  - pivot tables refreshed from their source, changed and made, from a refresh the caller computes
    (xlio computes no totals); slicers and timelines added, changed and connected;
  - protection, page setup, AutoFilters and sort states, frozen panes and the selection;
  - charts added to a sheet or as a chart sheet, changed (their data, titles, axes, legend, labels,
    series, trendlines, error bars and colors) and removed, those openpyxl and XlsxWriter write
    included;
  - tables, a range's notes and threaded comments, and its pictures, shapes and charts copied, or
    these moved to another sheet.

  Every part an edit does not touch is copied as stored.
- `read_csv` and `read_fixed_width` read CSV and fixed-width text into a one-sheet workbook as
  Excel opens such a file: each field converted as Excel converts it (numbers, dates, errors,
  text). `CsvOptions` says how to read a CSV file, `FixedWidthOptions` (its `Field`s) a
  fixed-width one; both are `TextOptions`.
- `convert_text` gives what a cell holds once a text is entered into it, as Excel stores it:
  typed into the cell, pasted into it, or opened as a field of a text file, on Excel for Windows
  or Mac.
- These three read a text as Excel does in en-US, or under the settings of another region given as
  `regional_settings=`: any object with the fields they are read by, each filled in (the separators,
  the short and long dates, the months' names and the others `convert_text` lists). Captured under
  the settings of Germany, Spain and Mexico, `read_fixed_width` under en-US's alone; formulas and
  number formats come out in English, as a file stores them.

Python 3.11 or later. The source is at <https://github.com/sheetmill/xlio>.

xlio is part of the [sheetmill](https://github.com/sheetmill) project, with
[xlformat](https://github.com/sheetmill/xlformat), which applies Excel number formats,
[xlrecalc](https://github.com/sheetmill/xlrecalc), which recalculates workbooks,
[sheetmosaic](https://github.com/sheetmill/sheetmosaic), which shows workbooks as Excel does, and
[xlcraft](https://github.com/sheetmill/xlcraft), which edits workbooks as Excel makes the edits.

xlio includes Excel's built-in table and pivot table styles and the preset shape geometries
from ECMA-376, under Ecma International's copyright notice, which is reproduced in the `NOTICE`
file of the source. The chart parts in `src/xlio/data/chartTemplates/` are the ones Excel writes,
as captured.

```{toctree}
:maxdepth: 2

api
binary
writing
quirks
changelog
```
