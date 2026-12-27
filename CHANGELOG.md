# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project adheres to [Semantic Versioning](https://semver.org/spec/v2.0.0.html).

## [Unreleased]

## [0.13.0] - 2026-12-26

**Files saved by 0.9.0 to 0.12.0 may be damaged:** unhiding or resetting rows below the last row of
a sheet with form controls lost rows of the controls' places, and Excel's repair of such a file
empties the sheet. `xlio.check` now finds such a file, and it can be mended (the first entry under
Fixed).

A dependent pinned to `xlio==0.12.*` moves to `xlio==0.13.*` to use what is added below: binary
workbooks (`.xlsb`) read, texts read by a region's settings, and a region's currency formats in an
edit. These changes can touch its code or results: `CsvOptions().delimiter` is `None` where it was
`","`; `xlio.check` refuses the damaged files above (Changed). `2:30PM`, without its space, is a
text and no longer a time; `=SUM(1;2)` and other texts that gave formulas stay texts; many texts that
stayed texts are numbers, dates or times, in CSV files above all; and a text entered over a number
format keeps or changes that format as in Excel (Fixed).

### Added
- `xlio.open` and `xlio.check` read binary workbooks (`.xlsb`), as the xlsx file of the same
  workbook reads: sheets with their names and states, every kind of cell, formulas (shared, array
  and data table ones, references to other sheets and workbooks, table references, functions newer
  than the format), shared strings with their runs and phonetic guides, defined names, merged
  ranges, calculation settings, the metadata of dynamic arrays and rich values, and styles in full
  (number formats, fonts, fills, borders, alignment, protection, named styles, differential formats,
  table styles, palette). Checked against the `.xlsx` Excel saved of the same workbooks, on both
  platforms (captures `binary_twins`, `windows_twins`). The parts are converted as they are read,
  and what is read and what it becomes both count against `ReadLimits`. A sheet's layout is read
  too: row and column sizes, outlines, views, panes and selections, tab colors, page setup, headers
  and footers, breaks, sheet and workbook protection, and the workbook's windows; and so are
  conditional formats and data validation, those of Excel 2010 included, hyperlinks, filters and
  sorts, tables, notes and threaded comments, sparklines, links to other workbooks with the values
  kept of them, and the styles of slicers and timelines. Drawings, charts and pictures, which such a
  file holds as an xlsx file does, are read as an xlsx file's are. Pivot tables are read with their
  fields, lines, filters, formats, calculated fields and items, and their caches with the records;
  so are slicers, of pivot tables and of tables, and timelines (capture `binary_pivots`). What is
  not read (scenarios, custom views, embedded objects and others: `docs/binary.md` lists them) is
  listed in `Sheet.unparsed`, `Workbook.unparsed` and the others by the path an xlsx file has it at
  and how many there are: an extension with its first record's type and, where known, its URI, a
  formula with its cells. What is read by the format's specification alone, no file of Excel's
  confirming it, is listed there too. `xlio.edit` and `xlio.patch` refuse a binary workbook, as
  before.
- `Workbook.format`: `"xlsx"` or `"xlsb"`, the kind of file that was opened, by what it holds and
  not by its name. A macro-enabled file or a template is `"xlsx"`, and `Workbook.kind` tells it
  apart.
- `regional_settings=` on `convert_text`, `read_csv` and `read_fixed_width`: a text is read by the
  settings of the region Excel runs in, not only en-US's. It takes any object with the fields a text
  is read by (`decimal_separator`, `thousands_separator`, `list_separator`, `short_date`,
  `long_date`, `am_pm`, `month_names`, `short_month_names`, `currency`, `currency_pattern`,
  `negative_currency_pattern`, `two_digit_year_max`), each filled in: one that is `None` is refused
  with an error that names it. Under Germany's settings `1,5` is 1.5, `1.234` is 1234, `1.2.2026` is
  1 February and `=SUM(1,5;2)` is stored as `SUM(1.5,2)`, and a CSV file is split at `;`. Checked
  against Excel for Windows and Mac under the settings of Germany, Spain and Mexico (captures
  `region_keys`, `region_paste`, `region_csv`); a fixed-width field is read by the same rules, not
  captured. The space in `p. m.` is an ordinary one or a no-break one alike on the Mac, and only the
  mark's own on Windows, where `am_pm` holds the marks Excel reads: the user's, but in a few locales
  marks of their own (captures `region_keys_ar`, `region_keys_co` and `region_keys_vorm`). Without
  it every text is read as en-US, as before.
- `xlio.edit.open(..., builtin_formats={6: code, ...})`: the codes written beside the currency
  formats' ids (5 to 8 and 41 to 44), where Excel writes those of the region it runs in. Without it
  they are en-US's, as before, so `5 €`, which gets id 6 under Germany's settings, would show
  dollars. Any other id is refused. The mapping gives, by id, the codes Excel shows for them in the
  region: `{6: "#,##0 €;[Red]-#,##0 €", 8: "#,##0.00 €;[Red]-#,##0.00 €"}` for whole amounts and
  those with cents in Germany (captures `currency_ids_de`, `currency_ids_en`, on both platforms).

### Changed
- `xlio.check` refuses a sheet with a form control whose place names no row, as in the damaged files
  the first entry under Fixed describes: it raises `PackageError` where it raised nothing. Neither
  Excel opens such a file without a repair (capture `control_rows`, on both platforms).
- A package is taken for a binary workbook by what its relationships say its workbook part is, no
  longer by holding a part named `xl/workbook.bin`.
- `CsvOptions.delimiter` is `None` by default, which is Excel's choice: what a first line `sep=;`
  names, else a tab in a file with a UTF-16 mark, else the region's list separator (a comma in
  en-US). Code that reads `CsvOptions().delimiter` gets `None` where it got `","`; a delimiter
  stated is taken as before.
- `read_csv` reads the dates of a large file with less work.

### Fixed
- **A save could silently damage a sheet with form controls, and Excel's repair of such a file
  empties the sheet.** Unhiding or resetting rows below the sheet's last row (`xlio.edit`'s
  `set_rows` with only `hidden=False`, or `reset_rows`) took the `<xdr:row>` tags out of the
  controls' places in the sheet, one for each such row, up to two for each control. 0.9.0, 0.10.0,
  0.10.1, 0.11.0 and 0.12.0 do so; 0.8.0 does not. Excel for Windows and Excel for Mac find a
  problem in such a file, even with a single tag gone, and offer to repair it: the repaired sheet
  has none of its cells and none of its controls (captures `control_rows` and `control_rows_repair`,
  on both platforms). `xlio.check` refuses such a file and names the control. Its cells are still in
  it, and so is each lost row's number, as loose text, so don't save over the file with what the
  repair leaves: in the sheet's XML part inside the package, the tag put back around the number
  gives the place again, `</xdr:colOff>1<xdr:rowOff>` becoming
  `</xdr:colOff><xdr:row>1</xdr:row><xdr:rowOff>`. Rows are now looked for in the sheet's cells
  alone, and the part after them is copied as it was. An embedded object's place, in `<oleObjects>`,
  is written the same way and lost its rows the same way; what Excel does with such a file is not
  captured, and `check` does not look for it.
- An amount given the built-in currency format in a workbook that has another code beside that id
  showed the other currency: `$5` as euros in a file saved in Germany. As Excel does, `xlio.edit`
  and `patch` now give the other code an id of its own, and the cells, cell styles and pivot tables
  that used it keep their look.
- `read_csv` obeys a first line `sep=;`, as Excel does: it names the delimiter and is no row. It was
  read as a row, and the file split at commas.
- `read_csv` splits a file with a UTF-16 mark at tabs, as Excel does, not at commas.
- A field of a CSV file is converted by the same rules as a text typed into a cell, which Excel
  does: `50 %`, `1,000%`, `Jan 2` and `1:45 p` were kept as text. Read as numbers and dates, however
  they come in, are amounts of euros with a space, cents or a sign (`5 €`, `€1,234.50`, `-€5`), a
  date after its time, and a month's name shortened or between slashes (`5-Sept-2026`,
  `5/Jan/2026`).
- `convert_text` and `read_csv` gave a formula for a text Excel keeps as text: `=SUM(1;2)`, `-1,5`
  or `=1,5+1`, an array whose rows differ in length. A text typed into a percentage that is no
  number gets the sign Excel's automatic percent entry adds (`12abc%`), and euros entered into a
  cell with a built-in date format take their own.
- An hour alone with its half of the day is a time, typed, pasted or in a CSV file: `2 PM`, `2 a`,
  `5 P` and, with a date, `1/2/2026 2 PM` and `2 p 1/2/2026` were kept as text, and so were
  `0:30 PM` (half past noon), `2:30:5 PM` and `25:3`. The mark needs a space before it:
  `2:30PM` and `2:30p` are texts, which were read as times. One mark may close a time, at the end of
  the text: the decimal separator, or the point of a short date written with points, so `2 PM,` and
  `14:30,` are times in Germany and Spain, and `2 PM.` in en-US and Germany but not in Spain; in
  en-US a comma may stand before a date (`2 PM, 1/2/2026`). A known deviation
  (`QUIRKS.md`, "An hour, the decimal separator and a date are a text"): of `2 PM. 1/2/2026` in
  en-US and `2 PM, 1/2/2026` in Spain Excel makes a number that is no date the text means, and xlio
  keeps the text (captures `region_keys_ends_en`,
  `region_keys_ends_de`, `region_keys_ends_es`).
- A month and its year or day may have a slash between them, and a slash or a hyphen a space on each
  side: `Mar/2026`, `Mar/26`, `5 - Mar - 2026` and `1 / 2 / 2026` were kept as text. A number that
  is no day of the month is a year, `Mar-32` March 2032 and `Mar 00` March 2000. `1/2/2026 13 PM` is
  a text with the date's format, and `-2 PM` is no formula (these two entries: captures
  `region_keys_times_en`, `region_keys_times_de`, `region_keys_more_en`, `region_keys_more_mx` and
  those pasted and opened, on both platforms).
- `convert_text` gives a cell another number format only where Excel does. A custom format is always
  kept: an amount, a time or a percentage entered over `yyyy-mm-dd` gave the cell a new one. A
  built-in date, time, fraction or percentage gives way to every entry of another kind: `1/2/2026`
  over `h:mm` kept the time's format, and `$5` over `# ?/?` the fraction's. An amount, a date or a
  time typed into a percentage is a text where it begins with a digit (`5 €%`, `13:45%`), as Excel's
  automatic percent entry leaves it, and `$5` typed there is 5, no longer 0.05 (captures
  `over_keys_en`, `over_paste_en`, `over_keys_de` and `over_paste_de`, on both platforms).
- `Sheet.rows` depended on what was read first: after a whole pass of `Sheet.cells` over a sheet
  with form controls, it also listed rows the file does not hold, two for each control, counted on
  from the last row, each with an empty `RowFormat`. A caller that takes the rows listed as part of
  the sheet saw it end that much lower. None of them was hidden or had a height or a format. Now a
  row is one in the sheet's cells (`<sheetData>`), whatever else is named `row`, and every property
  of a sheet answers the same before and after its cells.
- A sheet with form controls and a cell in the last rows was refused (`row 1048577 is off the
  sheet`) by `Sheet.cells` and `xlio.check`.
- `xlio.edit` wrote the name of a sheet called `TRUE` or `FALSE`, in any case, without quotes where
  it writes a reference to it (`TRUE!$A$1:$B$2`, the name of an AutoFilter's range); it quotes it
  now, as Excel does (capture `binary_twins`).
- What an extension (`<extLst>`) in a row or a cell holds is not read as rows, cells or formulas,
  even where its elements have the same names, and a save copies it as it is.

## [0.12.0] - 2026-12-21

A dependent pinned to `xlio==0.11.*` moves to `xlio==0.12.*` to use what is added below: what
drawing a chart needs, read as the file states it; the area, doughnut, radar and stock charts'
templates; Insert > Chart's category axis (`set_inserted_axis`), a pie's or doughnut's further
series and a doughnut's hole; a date axis's time units. These changes can touch its code or results:
`Chart.unparsed` lists fewer elements, as more are modeled; `add_series` and `set_series(color=...)`
refuse the chart kinds Excel was not recorded changing (Changed); a pie or doughnut the package adds
gets a point of its own color for each value, and a stock or scatter chart's hidden lines the width
of the workbook's theme version; a sheet whose part is missing raises `PackageError` where it raised
`KeyError`; and a package whose part names differ only in the case of ASCII letters is read where
it was refused (Fixed).

### Added
- What drawing a chart needs, read as the file states it (nothing applied): each element's look
  and text properties (`ChartFormat`: fill, line, effects and the text's face, size, bold, italic
  and color as a `TextBody`) for the chart area and its text (`Chart.format`), the plot area
  (`Chart.plot_format`), the legend (`Chart.legend_format`), titles (`ChartTitle.format`, and a
  typed title's runs in `ChartTitle.rich_text`), axes (`ChartAxis.format`), gridlines, data labels
  and a series' points (`ChartPoint`); manual layout (`ChartLayout`) of the plot area, the title
  and the legend; an axis's title, units, gridlines, tick marks, label position, alignment, offset
  and spacing, and where it crosses (`ChartAxis`); data labels (`ChartDataLabels`) of a group, a
  series and a point, with what they show, their position, separator and number format; and the
  legend's entries (`ChartLegendEntry`); and whether the chart area's corners are rounded
  (`Chart.rounded_corners`). `Chart.unparsed` no longer lists what these hold.
- A date axis's time units: `ChartAxis.base_time_unit`, `major_time_unit` and `minor_time_unit`
  (`baseTimeUnit`, `majorTimeUnit`, `minorTimeUnit` as stored: `days`, `months`, `years`), read on a
  `dateAx` only; on another axis, which the schema gives none, they stay in `Chart.unparsed`. A
  save without edits keeps them byte for byte, and the base unit
  `xlio.edit.Chart.set_inserted_axis` writes reads back through `base_time_unit`.
- The settings of the other chart kinds: a pie's or doughnut's first slice's angle, a doughnut's
  hole, a radar chart's style, a scatter chart's style, a line chart's marker flag, drop lines,
  high-low lines and up-down bars (`ChartGroup`, `ChartUpDownBars`), and a slice's explosion.
- `xlio.chart_template` gives Excel's own chart part for an area chart, a doughnut, a radar chart
  and a stock chart of high, low and close too (`areaChart`, `doughnutChart`, `radarChart`,
  `stockChart`), each its gallery's first item as Excel for Windows saves it.
- `xlio.edit.Chart`'s legend, title and gridlines setters, `add_series` on an area or radar chart
  and `set_group(grouping=...)` on an area chart are recorded on the new kinds too: they write what
  Excel writes (capture `chart_kind_changes`, both platforms), a 100% stacked area included, its
  value axis in percent, as Insert > Chart makes one (capture `chart_insert_percent`).
- `xlio.edit.Chart.set_data_labels` shows the values of an area, radar or stock chart in data
  labels at Excel's own place (no `position`), as its Show item does, and removes a doughnut's
  (capture `chart_kind_labels`). Showing a doughnut's labels is refused: not recorded.
- `xlio.edit.Chart.set_inserted_axis` makes a category axis the one Excel's Insert > Chart builds
  for the chart's categories, which a chart template's text axis is not: over dates, in a column,
  bar, line, area or stock chart, a date axis in their format with its base unit days, months or
  years by the smallest gap between them; over numbers, a text axis in their format; with no
  categories, no number format; a stock chart over anything but dates, a text axis (captures
  `chart_insert_axis`, `chart_insert_units`, `chart_insert_gaps`, `chart_insert_more`,
  `chart_insert_bare`, both platforms).
- `xlio.edit.Chart.add_series` adds a pie's or doughnut's further series as Excel inserts them, each
  ring colored point by point, every ring alike; and in a chart the package adds, each series of a
  pie or doughnut has a point of its own color for each of its values, past the template's three
  too, and its legend without categories states `rtl="0"` as Excel's does (captures
  `chart_insert_axis`, `chart_insert_bare`, both platforms).
- `xlio.edit.Chart.set_group(hole_size=...)` sets a doughnut's hole, 10 to 90 percent.

### Changed
- `xlio.edit.Chart.add_series` refuses a group of another type than a bar, line, scatter, area,
  radar, pie or doughnut chart, and `set_series(color=...)` a doughnut's series, as it refuses a
  radar or stock chart's: how Excel formats those is not recorded. Both wrote a form Excel was never
  seen writing.

### Fixed
- A package whose part names differ only in the case of ASCII letters from what its relationships
  give (`xl/worksheets/Sheet1.xml` where the workbook says `sheet1.xml`) was refused: no workbook part,
  or a `KeyError` reading the sheet, or its shared strings or styles taken as absent. Excel opens
  each of the six such packages captured without a repair and reads it whole, on both platforms
  (capture `part_name_case`: a sheet's entry, target or content type, the shared strings', the
  styles' or the workbook's entry); xlio now finds a part by the one stored name equivalent to
  it, as the package format compares part names (ASCII case-insensitive matching: A-Z taken as
  a-z, no other character changed, so `straße.xml` is not `strasse.xml`; ECMA-376 Part 2, 5th
  edition, 6.2.2.3), and keeps the stored names when it writes. Two stored names equivalent to
  the one asked for match neither: xlio's choice, not captured.
- Reading a sheet whose part the package lacks (the workbook names it, the archive has no such
  file) raised `KeyError` from the cells, the formulas or `xlio.check`; it raises `PackageError`
  now, as for any other damaged package.
- A scatter chart added by `xlio.edit.Sheet.add_chart` from `xlio.chart_template("scatterChart")`
  had its hidden series line 2.25 pt wide in every workbook, where Excel's Insert > Chart makes it
  as wide as the workbook's `defaultThemeVersion` says: 2.25 pt at 124226, 153222 and 164011, 1.5 pt
  at 166925, 3 pt at 202300 (a version between takes the nearest measured one below: xlio's choice);
  without one, three times the theme's first line style (the three themes measured: 2007's, 2013 to
  2022's and 2023's; for other themes xlio's choice). Now it takes that width, and so does a stock
  chart's (new in this release). The line is not drawn: nothing visible changes; to tell a file
  written so, its scatter series' `a:ln` without fill is `w="28575"` in a workbook of version 166925
  or 202300 (capture `chart_theme_version`, `chart_theme_lines`, `chart_theme_2013`, both
  platforms).
- A series that `xlio.edit.Chart.add_series` added to a pie or doughnut had its first point in its
  second point's color, so two neighboring slices of the new ring matched; Excel colors every ring
  as the first. To tell a file written so: its second series' first `dPt` is not `accent1`. Now each
  ring is colored as the first (capture `chart_insert_axis`, both platforms).
- A series added to a chart whose series have points of their own (`dPt`: a pie, or a bar chart of
  varied colors) was numbered past those points (in a pie of three points, `idx` 3 where Excel
  writes 1, and its `c16:uniqueId` likewise). Now the series is numbered one past the chart's
  highest series, as Excel numbers a pie's or doughnut's second series (capture
  `chart_insert_axis`, both platforms).

## [0.11.0] - 2026-12-19

A dependent pinned to `xlio==0.10.*` moves to `xlio==0.11.*` to use what is added below: charts
read, added, changed, copied and removed. These changes can touch its code or results:
`copy_drawings` copies charts where it refused them, returns a `dict` where it returned nothing,
takes the drawings Excel takes along with a block and no others, and needs `column_width` and
`row_height` for a drawing anchored to one cell; and `set_pivot_table` and `remove_pivot_table`
change the charts that show a table where they refused it (Changed, Fixed).

### Added
Reading charts:
- `Sheet.charts` gives the charts a sheet's drawing shows, a chart sheet's included, each a `Chart`
  read from its part with the drawing object that shows it (`Chart.frame`).
  `Workbook.chart(part)` reads any chart part by its name, without that object, for a part no
  sheet shows.
- A `Chart` holds its chart groups (`ChartGroup`, one per chart type as the file names it,
  `barChart` to `bubbleChart`), their series (`ChartSeries`) and the data each reads (`ChartData`:
  a reference, its cache as `NumCache`, `StrCache` or `MultiLevelStrCache`, a literal or a typed
  name), the axes (`ChartAxis`), the title (`ChartTitle`), the legend and the display settings. A
  series holds its trendlines (`ChartTrendline`), error bars (`ChartErrorBars`), fill
  (`DrawingFill`), line (`DrawingLine`), markers (`ChartMarker`, with their own fill and line) and
  whether its line is smoothed. `Chart.references` lists every reference in the part with its place
  (`ChartReference`), extensions and the ranges they hold as `sqref` included; what the model does
  not hold is in `unparsed`.
- A setting the file leaves out is given as Excel shows it. For most flags that goes by the program
  the workbook says saved it: openpyxl's charts hide the axes without `delete` and vary the colors
  without `varyColors`, XlsxWriter's do neither. `Chart` states the rule and each attribute what it
  gives.
- A chart of Excel 2016's newer kinds (a `chartEx` part) gives its references and keeps the rest
  (`Chart.chartex`); a frame that names one chart for newer Excel and another for older
  (`mc:AlternateContent`) gives both (`Chart.branch`).

Adding, copying and removing charts (`xlio.edit`):
- `Sheet.add_chart(chart, box=...)` puts a chart over a sheet's cells from its part's bytes, with
  its style and colors parts where given, numbered, named and related as Excel saves a chart it
  inserts. `Package.add_chart_sheet(chart, name=..., before=..., after=...)` adds a chart sheet
  showing one, as Excel writes a chart moved to a new sheet; before the active sheet unless told
  otherwise. Each returns an `AddedChart` (the parts, the frame's id and name), and
  `Package.chart` changes the chart in the same edit.
- `xlio.chart_template(kind, bar_dir="col")` gives Excel's own chart part for a chart it inserts by
  Insert > Chart, for a clustered column or bar chart (`barChart`), a line chart, a pie chart and a
  scatter chart, as Excel for Windows saves it (the Mac writes the same part but for its random
  ids), for `Sheet.add_chart`. The parts ship in `xlio/data/chartTemplates` (NOTICE). Excel also
  writes a style and a colors part with such a chart; xlio ships neither. They are Microsoft's own
  authored style definitions, substantial ones, and a chart does not need them: Excel opens it
  without them and draws it alike.
- `Sheet.move_drawings(source_sheet, area, rows=..., columns=...)` moves the pictures, shapes and
  charts over a block of cells cut to another sheet, and returns each chart part with its new one.
- `Sheet.remove_chart(name)`, or `remove_chart(part=...)` where two charts of a sheet have one name,
  removes a chart with its parts.

Changing a chart (`xlio.edit.Package.chart(part)`, a `Chart` of the editing layer). Each change is
written as Excel writes it, in the spelling the part has, openpyxl's and XlsxWriter's included, and
every other byte of the part is kept; an element the part lacks is put in its place. A change whose
form Excel was not recorded writing is refused:
- `set_reference(where, text)` gives a reference its text; `set_data` makes a data element hold a
  `numRef`, `strRef` or `multiLvlStrRef` with its text and cache, a literal or a typed name;
  `set_cache` gives a reference its cache or removes it; `set_extension` writes, replaces or removes
  an extension; `remove_data(where)` removes a series' name, categories or x values, as Excel writes
  a chart of numbers alone.
- `add_series(group)` adds a series, formatted by its position as Excel formats the series of a
  chart it inserts (the colors part's colors in turn, then their variations), and returns its
  place; `remove_series(where)` removes one, and `remove_format(where)` a series' own formatting,
  as Excel does for a series given other cells.
- `add_group("lineChart", secondary=...)` and `move_series(where, group)` make a column chart's
  series a line, on the primary or a secondary axis, as Change Chart Type > Combo writes it.
- `set_series(where, ...)` sets a series' color (`color`, or `"auto"` for Excel's automatic one): the
  fill of a bar, pie or area series, which may be a `ChartGradient`, and the line and the markers'
  fill and border of a line or scatter series, whichever it has. It also sets a line or scatter
  series' circle markers (`marker`), and a scatter series' line and whether it is smooth (`line`,
  `smooth`).
- `set_title(where, text=..., reference=...)` gives the chart's title, or an axis's, a text or a
  cell's reference, its look kept, adds one, or removes it.
- `set_legend(position)` shows the legend at a position (`r`, `l`, `t`, `b`, `tr`) or removes it.
- `set_group(where, grouping=..., gap_width=..., overlap=..., vary_colors=...)` sets a chart group's
  grouping and settings; a 100% stacked group shows its value axis in percent.
- `set_axis(where, ...)` removes an axis or shows it again (`deleted`), adds or removes its
  gridlines, makes a category axis a text or date axis (`kind`), sets its bounds, units, logarithmic
  scale, number format, major tick marks and where it crosses, each of them back with `"auto"` where
  Excel has an automatic one, and reverses its order.
- `set_data_labels(where, position=..., show_val=...)` shows a bar, column, line, scatter or pie
  chart's values in data labels at a position, moves the labels it has, or removes them.
- `add_trendline(series, type)`, `set_trendline(where)` and `remove_trendline(where)` add, change and
  remove a trendline of a bar, column, line or scatter series: each of Excel's six types, its order
  or period, name, forecasts, intercept, equation and R-squared. `set_error_bars(series,
  err_val_type, err_dir=...)` gives a series error bars in one direction, or removes them.
- `set_pivot_source(name)` sets the table a pivot chart's `pivotSource` names.
- What these add looks as Excel makes it look: in a chart the same edit added, and in one whose
  style part is one of Insert > Chart's own (201, 216, 227, 240, 251; gridlines and labels on other
  styles are refused), the style's look; in a stored chart without a style part, none: bare titles,
  legends and gridlines, data labels without text properties, markers without a color, an added
  series without a color of its own.

Besides charts:
- `xlio.edit.Package.date1904` says whether the edited workbook's dates count from 1904.

### Changed
- `xlio.edit.Sheet.copy_drawings` copies the charts over the range too, with their style and
  colors parts, instead of refusing it, and returns each chart part with its copy's (`dict[str,
  str]`) where it returned nothing. A copy of a chart that shows a pivot table (a PivotChart) shows
  the same table, as in Excel, and its pivot formats go into the table's other charts as Excel
  puts them, but for the known deviation (`QUIRKS.md`):
  "A pivot table's other charts never gain a label marked deleted".
- `xlio.edit.Sheet.copy_drawings` takes `column_width` and `row_height`, as `copy_comments` does, to
  measure a drawing whose size must be known. A block over a drawing anchored to a single cell, as
  openpyxl anchors a picture by default, now needs them.
- `xlio.edit.Workbook.set_pivot_table` renames a pivot table that a chart shows, and moves it to
  another sheet, instead of refusing to. The chart follows, as Excel writes it on both platforms:
  the table's new name and sheet in its `pivotSource`, its references moved with the cells, its
  caches kept.
- `xlio.edit.Sheet.remove_pivot_table` removes a pivot table that a chart shows instead of
  refusing it. The chart stays as a plain chart, as Excel writes it when the table is cleared or
  its rows deleted: its link to the table goes, and its series hold their names, category labels
  and values as literals, from the caches every file Excel saved holds. A chart without caches
  keeps its references instead. Every other byte of the chart is kept.
- Corrected here, not a change: the 0.10.1 entry on a part read again in the same process names a
  sheet's relationships among what is given from memory. The relationships of every part are, not a
  sheet's alone.

### Fixed
- `xlio.edit.Workbook.set_pivot_table` moving a pivot table on its own sheet left a chart that shows
  it reading the cells the table stood on. Its references move with the table. A file already
  written keeps the old references; `xlio.edit.Chart.set_reference` corrects them.
- `xlio.edit.Sheet.copy_drawings` copies the pictures and shapes Excel copies: those a block
  reaches to within one cell of each edge of, and none fixed to the sheet. It copied any whose
  top-left cell was in the block, so a block over a picture's corner alone took the picture along.
- Workbooks whose drawings openpyxl wrote are edited: `copy_drawings` refused them, and
  `add_picture` accepted the picture and then failed when the package was saved.
- An edit that adds, moves or renames sheets or names lists a workbook's chart sheets in
  `docProps/app.xml` once, under `Charts` as Excel does, and no longer under `Worksheets` too.
- Removing a slicer or timeline after its pivot table in the same edit
  (`xlio.edit.Sheet.remove_slicer`, `remove_timeline`) no longer asks for a refresh of the removed
  table. Removed before the table without that refresh, it is refused with an error that says to
  remove the table first.

## [0.10.1] - 2026-12-16

A patch release: xlio is faster where a process reads or edits the same workbooks again and
again, as the sheetmill packages' editing and rendering do. The API and every result are
unchanged.

### Changed
- Reading a pivot cache's records (`PivotCache.records()`, and with it a pivot table's refresh)
  is faster.
- An edited package written again with no edit made since (`Package.save_to` into a new
  `BytesIO`, `Package.workbook()`) gives the bytes of its last write without writing them again.
  A write that draws a new identifier or the time is still made afresh each time. The package
  keeps one copy of its last write in memory.
- A save no longer reads the edited package back to see whether a pivot cache's source changed
  where the edit could not have changed it: where every change is a cell's value outside each
  source.
- A part read again in the same process, from the same file or another holding the part byte for
  byte, is given from memory: a sheet's relationships, pivot cache definitions and pivot tables.
  Each workbook gets its own copy of any element in what it is given, and what is kept is bounded
  (4,096 readings, of parts 64 MB in size in all).

## [0.10.0] - 2026-12-15

A dependent pinned to `xlio==0.9.*` moves to `xlio==0.10.*` to use what is added below: shapes with
their text and theme styles, form controls, slicer and timeline frames and styles, SmartArt, the
preset shape geometries, and a pivot table's cell regions and own formats. These changes can touch
its code or results: `DrawingLine.fill`, `DrawingColor.kind`, `DrawingLine.dash` and
`DrawingObject.branch` give the names the file stores, and `DrawingLineFill` is `DrawingFillKind`;
`unparsed` no longer lists a pivot table's `formats` or a sheet's controls, and `set_pivot_table`
refuses a definition whose `formats` differ from the table's; an array formula marked for
recalculation is written with `aca` before `ref`; `Sheet.merge` writes a merge over a dynamic
array's spill where it refused one, and refuses one over any cell of an array formula entered as
such unless that array is one cell at the merge's top left; and VML shapes other than `v:shape`,
VML fields left unclosed and objects inside `mc:AlternateContent` are read where they were missed
(Changed, Fixed).

### Added
- A shape's or connector's own properties (`DrawingObject.shape`, a `DrawingShape`): its preset
  geometry (`rect`, `roundRect`, `straightConnector1`, ...) with its adjustment guides, a custom
  geometry kept raw, its fill (`DrawingFill`: none, solid, a pattern with both colors, a gradient's
  stops with its linear angle or its path and focus, a picture or its group's fill named), its
  outline, its effects by name with the first outer shadow read (`DrawingShadow`: blur, distance,
  direction, alignment, scale, skew, color), the macro, the click's link target (never followed)
  and the theme style reference (`DrawingShape.style`, a `ShapeStyle`: the line, fill and effect
  references' index and color as `StyleReference`, the font reference as `FontReference`).
  Nothing is applied: what the file leaves out is `None`.
  Strings are spelled as the file stores them; lengths are in EMU, angles in degrees and
  percentages fractions, each giving the stored integer back exactly.
- A shape's text (`DrawingShape.text`, a `TextBody`): its insets, anchor, wrap, vertical text,
  rotation, overflow, autofit with its font scale and line spacing reduction, and columns; its list
  style's levels; and its paragraphs (`TextParagraph`, with `TextParagraphProperties`: alignment,
  level, margin, indent, line and paragraph spacing as `TextSpacing`, the bullet's kind, default
  run properties), each with its runs, line breaks and fields (`TextRun`) and their character
  properties (`TextRunProperties`: typefaces, size in points, bold, italic, underline, strike,
  baseline, fill, highlight). `DrawingShape.text_link` gives the cell a shape's text is linked to
  (`textlink`), whose text as saved is the body's field.
- The theme's format scheme (`Theme.formats`, a `FormatScheme`): its fill, line, effect
  (`EffectStyle`) and background fill styles, in the file's order, read as a shape's own are,
  with `phClr` kept as a scheme color, for a shape's style reference to index.
- A sheet's form controls (`Sheet.controls`, each a `Control`): the sheet's `<controls>` entries,
  from their `mc:AlternateContent`, with the shape id that links each to its VML copy, its anchor
  and its options, and its `ctrlProps` part's properties (`FormControl`: object type, state,
  selection, value range, links, list items; each field the attribute's name in snake case).
  The VML copy gives its text box's runs (`VmlShape.text`, each a `VmlTextRun`: face, size in
  points, color, bold, italic, underline, paragraph; a line break in the markup, which Excel
  writes when it wraps a caption's line, is one space) and every client data field in order, a
  name repeated kept (`VmlShape.client_fields`). The sheet's `mc:AlternateContent` holding the
  controls is no longer listed in `unparsed`.
- A slicer's or a timeline's frame in the drawing names it (`DrawingObject.slicer`,
  `DrawingObject.timeline`), from whichever branch of its `mc:AlternateContent` holds the frame: a
  timeline is read as its fallback, a placeholder shape whose own name is empty.
- The workbook's slicer and timeline styles (`Styles.slicer_styles`, a `SlicerStyles`, and
  `Styles.timeline_styles`, a `TimelineStyles`): the default style's name and the workbook's own
  styles (`SlicerStyle`, `TimelineStyle`), each element (`SlicerStyleElement`,
  `TimelineStyleElement`) with its type as stored and its format, from the styles part's
  extension list of formats where Excel saves it: a slicer style's in `x14:dxfs`, a timeline
  style's in `x15:dxfs` (capture `timeline_styles`).
- A SmartArt diagram's frame gives its parts and the drawing Excel saves beside its data
  (`DrawingObject.diagram`, a `Diagram`): the data, layout, quick style and colors parts, and the
  saved drawing's shapes in z-order (`DiagramShape`: box and text box in EMU from the frame's top
  left, rotation, flips, and its properties read as a shape's are). A part named but absent is
  listed by its kind (`Diagram.missing`), never refused.
- The preset shape geometries of ECMA-376 Part 1, 5th edition
  (`xlio/data/presetShapeDefinitions.xml`, byte for byte as Ecma International publishes them,
  under the notice in `NOTICE`), read by
  `presets.shape(name)` and `presets.shape_names()`: each of the 186 presets' adjust defaults,
  guides, connection sites, text rectangle and paths (`PresetShape`, `PresetPath`). A guide's
  formula and every operand that may name a guide stay as stored, for an evaluator.
- A pivot table's column header caption (`PivotTable.column_header_caption`, the definition's
  `colHeaderCaption`): read, written by `set_pivot_table` as Excel writes it when the caption is
  set or the Column Labels cell typed over, and shown in that cell (capture `pivot_captions`).
- `DrawingLine` reads a line's ends (`head`, `tail`, each a `LineEnd`: `type`, `width`,
  `length`, such as `triangle`, `med`, `lg`), and its `compound`, `cap`, `join` and `alignment`.
- Each cell of a pivot table and its page fields with its region (`PivotTable.regions()`, by
  row and column, 1-based, a `PivotCellRegion`): every element type of the table's style that
  covers it, spelled as stored, lowest first, in the order Excel draws them
  (`PivotCellRegion.ORDER`); the row and column lines it is on; and the row and column stripes
  it is in where the style shows them, in bands of the sizes the table's style sets. Read from
  the table as stored, with no refresh, in compact, outline and tabular form, with blank lines,
  subtotal lines at each depth, page fields wrapped, and the style's headers and last column shown
  or not. Excel for Windows draws the top element in every cell of the 22 tables captured
  (`pivot_regions`, `pivot_regions_more`), and each element's extent, and the order where two
  meet, were read on such tables too (the `pivot_layers_*` captures). Cells of the location
  past what the table's stored lines reach are left out, so the map is bounded by what the file
  stores; header offsets past the location are refused (`ValueError`).
- A pivot table's own formats (`PivotTable.formats`, each a `PivotFormat`): the differential
  format (`dxf_id`, and `dxf` from the workbook's styles) and the area it covers, its settings
  as stored (`type`, `data_only`, `label_only`, `outline`, `grand_row`, `grand_col`, `field`,
  `axis`, `offset`, `field_position`, `collapsed_levels_are_subtotals`) with its fields' parts
  (`references`, each a `PivotAreaReference`: `field`, `selected`, `items`, `subtotals`).
  `PivotTable.format_cells(format)` gives the cells a format covers, read from the table as
  stored with no refresh, by the rules `xlio.edit`'s `refresh_pivot` lays formats by: in each
  workbook tested, the cells Excel formatted (`tests/files/pivot_formats`). It refuses what that
  refresh refuses, and a table with blank lines after items.

### Changed
- An array formula marked for recalculation is written `<f t="array" aca="1" ref="..." ca="1">`,
  `aca` before `ref`, as Excel orders it (capture `spill_merge`); it came after `ref`.
- `xlio.edit.Sheet.merge` writes a merge that meets a dynamic array's spill as Excel does (capture
  `spill_merge`, both platforms), where it refused one over the array's anchor: the formula stays
  at its anchor (or moves to the merge's empty top-left cell) as a one-cell array caching
  `#SPILL!`, marked for Excel to recalculate, and the cells it spilled over are emptied. A merge
  over an array formula entered as such stays refused, as Excel refuses it, now also where it
  covers only the array's other cells; one at a one-cell array's own cell is written.
- The known deviations from Excel are listed in `QUIRKS.md`, moved there from `CAPTURING.md`,
  and shown in the documentation as Quirks.
- `PivotTable.unparsed` no longer lists a table's `formats`, read now as `PivotTable.formats`;
  a record of a shape not modeled (an area by position or by cache index, an action other than
  formatting) is listed alone, as `formats/format`. `set_pivot_table` refuses a definition
  whose `formats` differ from the table's, as it refused one whose `unparsed` did.
- `DrawingLine.fill` gives the fill's element name, as the file stores it: `solidFill`, `noFill`,
  `gradFill` or `pattFill` in place of `solid`, `none`, `gradient` or `pattern`. Its type
  `DrawingLineFill` is now `DrawingFillKind`, shared with a shape's fill, which may also be
  `blipFill` or `grpFill`.
- `DrawingColor.kind` gives the color's element name: `srgbClr`, `schemeClr`, `sysClr`,
  `prstClr`, `hslClr` or `scrgbClr` in place of `srgb`, `scheme`, `system`, `preset`, `hsl` or
  `scrgb` (`DrawingColorKind`).
- `DrawingLine.dash` gives `custDash` for a custom dash, in place of `custom`, and
  `DrawingObject.branch` gives `Choice` or `Fallback`, the `mc:` element read, in place of
  `choice` or `fallback`.
- An edit of a workbook with pivot tables saves with less work: a package's relationships are
  read once per part, and a save reads its pivot caches' sources in the stored package first,
  writing the edited one out to compare them only where the edit may have changed a source.
- `ReadLimits.max_text_bytes` and `ReadLimits.UNTRUSTED` give the memory `read_csv` takes as
  `benchmarks/text_memory.py` measures it (`benchmarks/text_memory.txt`): 9.6 to 12.1 times a
  file's size for short distinct fields and 4.0 to 8.0 times for an ordinary file (they said 17
  and 8), and under about 0.4 GiB for an untrusted text file (0.6).

### Fixed
- `LimitError`, public since 0.1.0, was never listed; it is now documented.
- A form control or note whose VML shape is not a `v:shape` (`v:rect`, `v:roundrect`, `v:oval`,
  `v:line`, ...) is read as a `VmlShape` (`VmlShape.tag` gives the element): it was missing from
  `Sheet.legacy_drawing.shapes`. Excel for Mac writes a drop-down it makes as `v:rect` (capture
  `vml_elements`).
- A VML shape whose `x:ClientData` fields, or its `x:Anchor`, `x:Row` or `x:Column`, are left
  unclosed (VML that is not well-formed) has each field read: every other one was lost.
- An object an anchor holds inside `mc:AlternateContent`, as Excel writes a slicer's or a
  timeline's frame, is read from the branch taken (`DrawingObject.alternate`, `branch`), as a
  group's members already were: it was an object of kind `other`, without its name.

## [0.9.0] - 2026-12-12

A dependent pinned to `xlio==0.8.*` moves to `xlio==0.9.*` to use what is added below: pivot
tables, slicers and timelines read, refreshed, changed and made, protection, page setup, filters
and frozen panes. Four changes can touch its code: a font's flags may be `None`,
`xlio.edit.PictureBox` is `DrawingBox`, `unparsed` no longer lists what is now read, and
`add_conditional_format` over a pivot table's values makes the table's rule and returns the cells
it applies to (Changed).

### Added

Pivot tables. xlio computes no totals: a refresh is the result of a computation
(`xlrecalc.pivot.compute`'s, field for field) given as an `xlio.edit.PivotRefresh`, and xlio lays
it out and writes the cache, its records, the table and its cells as Excel does.

- `Sheet.pivot_tables`: a sheet's pivot tables with the cache each reads from (`PivotTable`,
  `PivotCache` and their parts): location, fields and items, row and column lines, data fields,
  filters, calculated fields and items, groupings, style, and the options of Excel's PivotTable
  Options dialog; `PivotCache.records()` streams the cache's records under `ReadLimits.max_cells`.
  What is not modeled is listed in `unparsed`.
- `xlio.edit.Sheet.refresh_pivot(name, refresh)` and
  `xlio.edit.Workbook.refresh_pivots(refreshes)`: pivot tables refreshed from their source as
  Excel refreshes them, tables that share a cache together. The source is a range of the workbook,
  whole columns, a table or a name. Every layout is laid out: compact, outline and tabular form,
  mixed too, and the classic layout; the values on the rows or the columns; subtotals, by function
  too; report filters; merged, repeated and collapsed labels; blank lines; borders where the table
  has no style. A source whose columns changed, or whose values no longer fit a grouping, changes
  the fields as in Excel, and a table without room shows `#SPILL!` in one cell.
- Text holding control characters, or written like `_xHHHH_`, is written in a pivot cache, a
  table and a slicer in Excel's form (`_xhhhh_`, capture `pivot_control_text`) and read back as
  the cells hold it.
- A refresh keeps what a person did to the table: the formats given to parts of it and the
  conditional formats of its fields (each of the dialog's "Apply Rule To" choices) go where their
  cells go, and filters, sorts, slicers' and timelines' choices, calculated items and renamed
  items stay. As in Excel, a sheet's other conditional formats no longer cover the table's values
  after it; they move with the part of a table they lie on, and give way where it comes to stand.
- A conditional format over a pivot table's values is the table's, as Excel's New Formatting Rule
  dialog makes one for selected cells: `xlio.edit.Sheet.add_conditional_format` writes the values'
  areas in the table's part, so that a refresh or a change keeps the rule on the same items, and
  returns the cells it applies to (Changed). `clear_conditional_formats` cuts such rules as Clear
  Rules does, their areas made anew.
- `xlio.edit.Sheet.add_pivot_table(source, refresh, *, row, column, ...)`: a pivot table made as
  Excel's Insert > PivotTable makes one, its fields, values, form, totals, texts, style, filters,
  groupings, calculated fields and items and the dialog's options given; `share_cache_with` puts
  it on the cache of another table over the same source. `remove_pivot_table(name)` takes one away
  as Clear All does.
- `xlio.edit.Workbook.set_pivot_table(table, definition, refreshes, *, cell=None)`: a pivot table
  changed to the definition given, the reader's `PivotTable` with what changes replaced: its
  fields moved between the areas, taken off and put back, grouped and ungrouped; their subtotals,
  form, sort, caption and items; its values and how they are shown; its filters, source, name,
  options and, with `cell`, its place, on another sheet too. A definition that contradicts itself
  is refused, naming where, before anything is written. `pivot_formats_dropped` tells which of the
  table's formats, and which conditional formats of its fields, a change would drop for good.
- `xlio.edit.Workbook.set_calculated_fields` and `set_calculated_items`: the calculated fields and
  items of a pivot cache replaced, with every pivot table on it.
- `xlio.edit.Workbook.stale_pivot_caches()`: the pivot caches whose source no longer holds what
  their records say, with the cells that differ (`xlio.edit.StaleSource`).
- `xlio.cache_field_names(headers)`: the names a pivot cache gives a source's columns, a repeated
  header numbered as Excel numbers it; `xlio.ALL_ITEMS`, a pivot line's member for every item.

Slicers and timelines.

- Read: `Workbook.slicer_caches` and `timeline_caches` (what each filters, and the items or dates
  chosen), `Sheet.slicers` and `Sheet.timelines`.
- `xlio.edit.Sheet.add_slicer`, `add_timeline`, `set_slicer`, `set_timeline`, `remove_slicer` and
  `remove_timeline`; `xlio.edit.Workbook.set_slicer_items` and `set_timeline_selection` choose in
  them, `set_slicer_tables` and `set_timeline_tables` connect them to pivot tables, and
  `set_slicer_cache` changes what the Slicer Settings dialog sets. On grouped fields too.

What a pivot table or slicer may hold that xlio does not write yet is refused by name, before
anything is changed: a source in another workbook, a connection or a data model, a table
AutoFormat of Excel 2003, a timeline on dates grouped in place, some of a table's own formats
beside blank lines, report filters laid across columns or subtotals by function on the columns,
and a table of more than 5,000,000 value cells, the empty ones counted.

Sheets and workbooks.

- Protection: `Sheet.protection` and `Workbook.protection` are read (`PasswordHash.verify` checks
  a password), `xlio.password_hash` makes the hash Excel stores, and
  `xlio.edit.Sheet.set_protection` and `xlio.edit.Workbook.set_protection` write them.
- `xlio.edit.Sheet.set_page_setup(PageSetupChange)`: paper, orientation, scale and fitting,
  margins, print options, headers and footers. What Excel takes from the machine's printer is not
  written.
- `xlio.edit.Sheet.set_autofilter`, `set_sort_state` and `set_table_sort_state`: a sheet's
  AutoFilter with its criteria, and the sort state of a range or a table; which rows are hidden
  and in what order is the caller's.
- `xlio.edit.Sheet.freeze(rows, columns)`, `unfreeze()` and `set_selection(areas, *,
  active_cell=None)`.
- `xlio.edit.Sheet.copy_table`, `copy_comments` and `copy_drawings`: a table, the notes and
  threaded comments of a range, and its pictures and shapes, copied as Excel pastes them; the
  cells are the caller's. `add_reply` answers a threaded comment.
- Rows and columns: `outline_level`, `collapsed` and `style` on `xlio.edit.ColumnChange` and
  `RowChange`, `reset_columns` and `reset_rows` (back to the sheet's defaults),
  `set_outline_properties`, and `thick_top` and `thick_bottom` on `RowChange` and `SheetFormat`,
  the marks Excel writes beside thick borders.
- `xlio.edit.Styles.add_differential(dxf)`: a differential format added to the workbook's list,
  for a color filter. `Table.insert_row`, read and written. `Workbook.external_books`: the
  workbook each external link reads, in the order formulas number links.
- A merge over cells of a shared formula is made where no cell is left without its text: it keeps
  the group's first cell, or empties the whole group. Otherwise the message names the cell whose
  own formula is to be written first.

### Changed
- `xlio.Font`'s flags (`bold`, `italic`, `strike`, `outline`, `shadow`, `condense`, `extend`) are
  `bool | None`: `True` where the file sets the flag, `False` where it turns it off (`<b
  val="0"/>`), `None`, the default, where it does not say. Before, `False` stood for both. Code
  reading `if font.bold:` sees no change; code comparing a flag with `False`, or two fonts, does.
  A differential format's font is written as given: `False` turns the flag off over the cell's own
  (`xlio.edit.Change(bold=False)` wrote nothing before), and an underline of `none` is kept.
- `xlio.edit.PictureBox` is `xlio.edit.DrawingBox`, since it places other shapes too: code naming
  the class changes the name.
- `Workbook.unparsed` no longer lists the workbook's `pivotCaches` and `workbookProtection`, nor
  `Sheet.unparsed` a sheet's `sheetProtection`: they are read as `Sheet.pivot_tables`,
  `Workbook.protection` and `Sheet.protection`.
- `xlio.edit.Sheet.add_conditional_format` returns the cells the rule applies to, which it did
  not. A rule over the values of one pivot table alone, its totals included, is written as the
  table's (`pivot="1"`, its areas in the table's part), as Excel's dialog writes it, where it was
  the sheet's; Excel puts the rule of a group's every line and its subtotal on the subtotal alone,
  and xlio does too, so fewer cells than given come back. A rule with any cell off the values stays
  the sheet's own.
- An edit of cells a pivot cache reads takes off the mark by which Excel knows its source
  unchanged, as Excel's own edit does.
- The README, the documentation and `SECURITY.md` name the sheetmill renderer by its current name,
  [sheetmosaic](https://pypi.org/project/sheetmosaic/), the name sheetpeek now goes by, and cite
  its captures in its repository. `SECURITY.md` routes xlcraft's reports to its repository too.

### Fixed
- Text written to a workbook that another program saved with prefixed XML. Where the shared
  strings' elements carry a prefix (`<x:sst>`, which Excel never writes), 0.8.0 added new texts
  without it, and Excel does not open such a file without repairing it (capture `strings_prefix`,
  both platforms). A file saved that way has plain `<si>` entries beside `<x:si>` ones in
  `xl/sharedStrings.xml`: write it again from the original.
- Text written to a workbook whose shared strings are one empty element (`<sst/>`), as another
  program leaves a workbook without texts, raised `PackageError` and saved nothing.
- A conditional format added first on a sheet that holds a pivot table with conditional formats on
  its fields moves those down in the table's part too, which names them by their priority: 0.8.0
  moved them on the sheet alone, and the two no longer matched.
- Cell formats are added to a styles part whose elements carry a prefix, which raised an
  `IndexError`; the part is then written without the prefix, as Excel writes it.
- `xlio.edit.Sheet.add_table` writes its columns' `data_dxf_id`, `header_row_dxf_id` and (with
  totals) `totals_row_dxf_id`, which it ignored.
- A table, picture or note added to a sheet whose root binds no `r` prefix (openpyxl's sheets) is
  no longer written with an unbound `r:id`: the root declares the namespace, as Excel's do.
- Text holding a control character (U+0001 to U+001F but tab and line feed) broke the part it was
  written into, which then no longer opened: a hyperlink's display or tooltip, a conditional
  format's text and formulas, a data validation's prompt, error and formulas, a note's text and
  author, a header or footer, a defined name's formula or comment. Each is written in Excel's
  `_xHHHH_` form now, and a literal `_xHHHH_` with its underscore escaped, so that the text reads
  back as given; formulas, taken in file form, keep the rest as given. Where a part has no such
  form (a threaded comment, a link's target, a sheet's name), the text is refused by name. The
  reader decodes the form in hyperlinks, validations, a rule's text, headers and footers, as Excel
  does.
- A cell given a text that spells the escape of a stored shared string (`a_x0002_b`, beside a
  stored `a\x02b`) showed that string: the shared strings are matched as the cells show them.
- `xlio.edit.Sheet.set_calculated_column` adds the column's differential format to `styles.xml`
  once: each further `save`, `save_to` or `Package.workbook()` while the change is pending added
  it again and moved the column's `dataDxfId` to the new copy.

## [0.8.0] - 2026-12-06

A dependent pinned to `xlio==0.7.*` moves to `xlio==0.8.*` to use what is added below: the
editing layer `xlio.edit`, and `patch`'s number formats and calculated columns. Its readings keep
their types; `patch` now writes text to the shared strings, keeps `<dimension>` current and prunes
the calculation chain, and `Sheet.unparsed` no longer lists data validations (Changed).

### Changed
- `TableColumn.name` decodes the name's `_xHHHH_` escapes, as Excel reads them: a header with a
  line break, which Excel stores as `_x000a_`, reads as the line break. It gave the stored text.
- `patch` writes text to the shared strings, as Excel writes it, not in the cell
  (`t="inlineStr"`): a text the part holds as a plain string, in the same case, is reused and any
  other appended, with `count` and `uniqueCount` set; a workbook without shared strings gains
  the part. Existing entries keep their bytes; an entry no cell refers to any more is kept until
  Excel's next save drops it. The text of `fills` is written as Excel writes the text an array
  formula fills: a formula's cached string (`t="str"`), not in the shared strings. A dynamic
  array's master writes `t` before `cm`, as Excel does.
- `patch` keeps a sheet's `<dimension>` current, as Excel's save writes it: widened to hold the
  cells and rows an edit adds, narrowed when an edit empties its last cells (the part is read
  once more for that), `A1` for a sheet left empty. A row the edits leave with no cell and no
  attribute of its own is dropped, as Excel drops it, and a row added carries the sheet's
  `x14ac:dyDescent`, as Excel writes it on every row.
- `patch` prunes the calculation chain as Excel's save does: the entry of each
  cell whose formula an edit replaces with a constant or empties goes, passing its `l` and `i`
  to the next entry, and the part goes, with its relationship and content type, when no entry is
  left; before, the chain was kept as written. A formula rewritten as another formula keeps its
  entry.
- `Hyperlink.ref` defaults to `""`, so that a link made to add one needs no range of its own.
- `Sheet.unparsed` no longer lists a sheet's `dataValidations`: they are read, as
  `Sheet.data_validations`. A consumer that read them from `unparsed` now reads
  `Sheet.data_validations`.

### Added
- `xlio.edit`, an editing layer over xlio's reading and writing, internal like the rest of xlio (it
  may change in any minor release; dependents pin `xlio==0.8.*`): `xlio.edit.open` gives a `Package`
  whose parts can be read, set, added, removed and related, whose sheets' cells are written through
  `Sheet` (values, formulas, cached results, recalculation marks, the values an array formula fills,
  a cell format per cell; text to the shared strings; the calculation chain pruned as `patch`
  prunes it), and whose cell formats are made or found
  through `Styles` with a `Change` (number format, by code or by a built-in format's id, as Excel
  writes the short date, 14, and with the record Excel writes for the currency and accounting ones;
  font name, size, bold, italic, underline, strike, color, superscript and subscript; pattern fills
  and their colors; border sides with colors, diagonals; alignment with indent, rotation, wrapping
  and shrinking; protection; the quote prefix of a text entered after an apostrophe). Colors are RGB
  text or an `xlio.Color` (theme with tint, palette, automatic). Each change is written as Excel for
  Mac and Excel for Windows write it, rotations and palette and automatic colors as Excel for
  Windows does. The edited state reads back as an `xlio.Workbook` and saves atomically or to any
  stream.
- `xlio.edit.Sheet.set_calculated_column(table, column, calculated)` makes a column of a table on
  the sheet (stored, or added in the same edit) a calculated column, written as `patch`'s
  `calculated_formulas` writes it (captures `table_calc`, `table_dxf`, `table_grow`): the column's
  `calculatedColumnFormula` and a `dataDxfId` added through the edit's `Styles`; `None` removes
  the formula. An unknown table or column raises `KeyError` at the call.
- `xlio.CellEdit(..., number_format=...)` gives an edited cell a number format through `patch`,
  merged into the cell's own format as Excel's Format Cells merges one (capture `style_apply`) and
  as Excel formats the cells a typed formula fills in a table column (capture `table_dxf`, both
  platforms): only the number format changes, an identical cell format is reused, else one is
  appended. A code or a built-in format's id, as `xlio.edit.Change(number_format=...)` takes it.
- `xlio.patch(..., calculated_formulas=...)` makes table columns calculated columns, as Excel
  records one when a formula typed into the column fills it (captures `table_calc` and
  `table_dxf`, alike on both platforms): table name → column name → `xlio.CalculatedColumn(formula,
  number_format="General")` writes the column's `calculatedColumnFormula` and a `dataDxfId` naming
  a new differential format with the typed cell's number format; `None` removes the formula and
  keeps the data format, as clearing the column does. The cells stay the caller's.
- `xlio.edit.Sheet.clear_data_validations(first_row, first_column, last_row, last_column)` takes a
  range out of every data validation rule, as Data Validation's Clear All does on both platforms:
  each rule's ranges lose its cells (the areas it does not touch first, then the pieces of those it
  cuts), a rule left with none goes, a rule in the Excel 2010 extension likewise.
- `xlio.edit.Styles.differential(change)` gives a conditional format rule's own format from a
  `Change`: the font, fill, border and number format it sets, a solid fill as Excel's Format Cells
  writes a rule's (no pattern named, its color the background). `add_conditional_format` writes
  each rule its own `dxf`, identical or not, as Excel saves them.
- `xlio.edit.Styles.style_format(base, name)` gives the format of a cell with a named cell style
  applied, as Excel's Cell Styles gallery applies one on both platforms: the parts the style
  includes come from the style, the rest stay the cell's own, the apply flags set where they
  differ. A link's cell takes `"Hyperlink"`. A built-in style the workbook lacks is added as Excel
  adds it, its records from Excel's own definitions (captured on both platforms: the body styles'
  fonts are in the theme's minor font, 11 points on Windows and 12 on the Mac; Title's in its
  major font).
- `Table.style_regions(style, *, hidden_rows=(), hidden_columns=())` gives each element of a table
  style that applies to the table with its regions, in the order that stacks them, and
  `Table.cell_formats(style, ...)` the format the style gives each cell, its lines placed per cell
  as Excel's Convert to Range writes them (a line two cells share on the lower or right one).
  `xlio.edit.Styles.table_format(base, dxf)` writes such a format into a cell's format beneath the
  cell's own, as Convert to Range does on both platforms: the cell's own fill, font parts, number
  format and border sides win.
- `Sheet.sparkline_groups`: a sheet's sparkline groups (the new `SparklineGroup`, fields in the
  file's spellings: `sparklines` as (formula, cell) pairs, `type`, `date_axis`,
  `date_axis_formula`, `display_empty_cells_as`, the point flags, the axis settings, `line_weight`
  and the eight colors), read from the Excel 2010 extension, which stays listed in
  `Sheet.extensions`. `xlio.edit.Sheet.add_sparkline_group(group)` writes a group as given, as
  Excel saves one on both platforms: in the sheet's sparkline extension, in its place after the
  conditional-format and validation extensions, before the sheet's groups, with a random revision
  id. A `SparklineGroup` made to add one has the defaults of a line group Excel's Create Sparklines
  dialog makes; a cell given a second sparkline is refused.
- `xlio.edit.Sheet` changes columns, rows and merges as Excel writes them:
  `set_columns(first, last, ColumnChange(width, custom_width, best_fit, hidden, format))`,
  `set_rows(first, last, RowChange(height, custom_height, hidden, format, descent))`, `merge`,
  `unmerge`, and `set_sheet_format(SheetFormat(default_column_width, base_column_width,
  default_row_height, custom_height, descent))`. A change inside a `<col>` splits it and columns
  left alike share one again.
  Merges, unmerges and cell changes apply in the order they are made, as Excel applies one edit
  after another: a merge copies the top-left cell's format as earlier changes left it, and a merge
  made in the same edit can be undone.
- `xlio.edit.Package.book`, a `Workbook` that adds, moves, hides, shows and selects sheets and sets
  and removes defined names, as Excel writes them on both platforms: `create_sheet(name=None, *,
  position=None)` (an empty worksheet whose `Sheet` takes cells in the same edit), `move_sheet`,
  `set_sheet_state`, `set_active_sheet`, `select_sheets`, `set_name(name, formula, *, sheet=None,
  comment=None)` and `remove_name`; `Sheet.set_tab_color` colors a sheet's tab. A call Excel refuses
  raises at once and changes nothing; positions count as `xlio.Sheet.index` does. `create_sheet`
  takes the new sheet's defaults as `sheet_format=` (a `SheetFormat`, the fields given only).
  `docProps/app.xml` titles a name scoped to a sheet with the sheet's name as Excel writes it
  (`'Other sheet'!Local`, a quote doubled, a cell reference or a leading digit quoted).
- `xlio.edit.Sheet.clear_hyperlinks`, `clear_notes` and `clear_conditional_formats` take a range's
  hyperlinks, notes and threaded comments, and conditional formats away, as Excel's Clear menu
  does: the parts, relationships and elements they leave empty go too, and a conditional
  format's ranges are cut as Excel cuts them.
- `xlio.edit.Sheet.set_hyperlink(first_row, first_column, last_row, last_column, link)`,
  `add_table(first_row, first_column, last_row, last_column, *, columns, name, style, header,
  totals, insert_row)` (`insert_row`: the only data row the row for new data, `insertRow`;
  returning the table's name; its style by default the workbook's default table style, as
  Excel gives one; `header=False` is refused, since Excel then inserts a header row, a cell edit for
  the caller) and `add_data_validation(areas, validation)` write a hyperlink, a table and a
  validation as Excel saves them on both platforms, each made in its schema place, with random
  revision ids; `xlio.edit.Areas` is several rectangles. The link and the validation are the
  reader's `Hyperlink` and the new `DataValidation`; a table's
  columns are `TableColumn`s and its style a `TableStyleInfo`. A column name is written escaped as
  Excel stores it (a control character as its `_xHHHH_` escape, an underscore that would read as
  one as `_x005F_`).
- `xlio.edit.Sheet.add_conditional_format(areas, rule, *, position="first")` writes the reader's
  `Rule` as Excel saves a conditional format on both platforms: the format a new differential format
  of the workbook (each rule its own), a data bar's Excel 2010 twin joined by a random id, a rule of
  the extension alone written there. With `position="first"` a rule takes priority 1, as Excel's New
  Rule dialog adds one; with `"last"` the next priority after the sheet's, as its object model does;
  either way it goes after the sheet's formats, or at the end of the one whose ranges are the same.
  The formats of rules added in one edit are numbered last rule first, as Excel numbers them. A
  format's number format given by its code takes the id and code Excel gives it in a differential
  format, on both platforms (captures `dxf_ids` and `dxf_ids_rest`): a built-in format Excel's own
  (`0%` is 13, `# ?/?` is 17, written `#\ ?/?`, a date's space escaped), a custom code the
  workbook holds its id, another custom code a new id from 164 without a `numFmts` record; the
  data format of `patch`'s calculated columns is written so.
- `xlio.edit.Sheet.set_note(row, column, text, *, author="", box)` and `add_comment(row, column,
  text, *, author, replies=(), when=None, box)` write a note and a threaded comment as Excel writes
  them (notes on both platforms, by the edit's platform; threads with their persons and
  placeholder note); `box` is an `xlio.edit.NoteBox` (the note box's anchor and its position and
  size in points), measured by the caller.
- `xlio.edit.Sheet.add_picture(image, *, box, name=None, description=None, lock_aspect=True)` puts a
  PNG, GIF, JPEG, TIFF, EMF or WMF picture over the cells as Excel inserts one on both platforms
  (its dialog and its object model): the drawing part, the image stored once as it is, Excel's ids
  and names, the aspect ratio locked as the dialog locks it; `box` is an `xlio.edit.PictureBox` (the
  anchor and the picture's position and size in EMUs), measured by the caller. BMP and WebP are
  refused (Excel stores them as PNG). `cstate="print"` marks the picture for print-quality
  compression (`a:blip cstate`), as Excel's Insert Picture dialog marks one shown at 220.5 ppi or
  more, across or down (Excel for Windows shows a picture at its file's resolution, Excel for Mac
  at a size in whole points, rounded down, so that its pixel size counts as well); the caller
  decides, and the bytes are kept as given, where Excel stores a marked picture resampled to about
  220 ppi (a JPEG or a smaller PNG) whenever that is smaller than the file given: a known
  deviation. `xlio.edit.image_size(image)` gives an image's size and resolution as Excel sizes a
  picture on both platforms: a JPEG's EXIF resolution before its JFIF density, an EMF's frame in
  its reference device's pixels, rounded up, with no resolution; `None` where the image gives
  none. `xlio.edit.image_type(image)` gives the type `add_picture` takes an image as, from its
  first bytes.
- `Sheet.data_validations`: a sheet's data validation rules (`DataValidation`), those of
  `dataValidations` and of the Excel 2010 extension.
- `xlio.edit.Package.set` of the workbook part is followed at once by the sheet list, `sheet` and
  `book`, and `docProps/app.xml` lists the sheets and names it holds at the save; `remove` of a
  table's part also takes it out of its sheet's `<tableParts>`; `add` of a part removed earlier in
  the same edit replaces it.
- `xlio.edit.open(..., platform=)`: which Excel's rules an edit follows where the platforms write
  differently (`"windows"` by default): a note's font, fill and box; the fonts of a built-in cell
  style the workbook lacks; and whether hiding the active first sheet scrolls the tabs
  (`firstSheet`, Windows only).
- `convert_text(text, options, *, entry, platform, cell_format)` gives what a cell holds once a text
  is entered into it, as Excel stores it (`TextValue`: value, formula, number format, quote prefix,
  wrapping): typed into the cell, pasted into it, or opened as a field of a text file, with the
  cell's number format beforehand taking part, on Excel for Windows or Mac. `read_csv` converts each
  field through it. `ValueOptions` holds the conversion options; `TextOptions` extends it.
- The documentation states what `patch` keeps, changes and refuses (`docs/writing.md`, and a
  section of the README): every part it does not edit stored as it was, compressed bytes
  included, which `tests/test_preserve.py` checks on workbooks Excel saved.

### Fixed
- A part xlio makes (the shared strings, `metadata.xml`, the rich-data parts, a relationships
  part) has CR LF after its XML declaration, as every part Excel saves has; it had LF.
- `patch` given no `translate` refuses, with a `PackageError` naming the cell, a shared formula's
  master replaced while a cell of its group keeps it; it stopped on an assertion.

## [0.7.0] - 2026-11-30

A dependent pinned to `xlio==0.6.*` moves to `xlio==0.7.*` to use what is added below; the
readings it already uses keep their types, and `patch` now writes the newer errors as rich values
(Changed).

### Added
- `read_fixed_width(source, FixedWidthOptions(fields=...))` reads a fixed-width text file as
  Excel's `Workbooks.OpenText` with `DataType:=xlFixedWidth` opens it, given each field's start
  (`Field(start, type)`, the `FieldInfo` pair) and type: `"general"` (a CSV field's conversions,
  and `Jan 2` a date), `"text"`, `"skip"`, or a date order (`"mdy"`, `"dmy"`, `"ymd"`, `"myd"`,
  `"dym"`, `"ydm"`). Spaces at a field's edges are dropped, tabs kept; the last field takes the
  rest of the line; fields are taken in the order of their starts, the later of two at one start
  winning, and a field at 0 is added when none starts there. `FixedWidthOptions.start_row` skips
  the lines before it, and `FixedWidthOptions.from_widths` makes the fields from widths. Given
  no fields, each line is one General cell, as Excel reads it given no breaks. Without an
  `encoding`, a file is read as Windows-1252, a UTF-8 byte order mark dropped, so positions in a
  UTF-8 file count its bytes; `encoding="utf-8"` counts characters. The other `TextOptions`
  apply as for `read_csv`. Excel for Mac and Excel for Windows read these files alike (capture
  `fixed_width`, on both platforms).
- `patch(..., recalculate={sheet: {(row, col), ...}})` marks the listed formula cells for Excel
  to recalculate: `ca="1"` on the cell's formula, and `aca="1"` too on an array formula's master.
  A listed cell without a formula is left as it is; cells not listed keep the marks they have.
  Excel opens a file so marked on both platforms, and a blocked dynamic array in it spills once
  the cells in its way are cleared, as in a file without the marks (capture `recalc_marks`).
- `CalcProperties.full_precision` (`Workbook.calc`): `False` where the workbook sets Excel's "Set
  precision as displayed" (`<calcPr fullPrecision="0">`), `True` when the attribute is absent.
  `patch` keeps it as written when it rewrites `<calcPr>`.
- A group shape's members are objects of their own (`DrawingObject.children`, in z-order,
  nested groups with theirs, a member of `mc:AlternateContent` in its place), each with its box
  as fractions of its group's box (`DrawingObject.frame`), and every object's own rotation and
  flips (`DrawingObject.rotation`, `flip_h`, `flip_v`). Excel draws a group in its anchor's box
  whatever the group's `a:xfrm` says, under each anchor kind, its members by the linear map from
  the child extent onto that box (a member past the extent drawn past the box), a 90° group's
  box turned about its center, and flips mirroring the members (capture `group_place`, the same
  on both platforms). A group whose child extent is zero or absent gives its members no frame:
  Excel for Mac draws them at their size in EMU, outside the anchor's box. Members are read
  without recursion, so nesting costs time in proportion to the part's size.
- `Picture.outline` reads the picture's `a:ln` as written (`DrawingLine`): its width in EMU,
  its fill (`solid`, `none`, `gradient`, `pattern`), a solid fill's color, and its dash
  (`a:prstDash`'s value, or `custom`). The color is a `DrawingColor` as written (`srgb`,
  `scheme`, `system`, `preset`, `hsl` or `scrgb`; its value, a system color's `lastClr`, and its
  modifiers in order); applying the modifiers and resolving a scheme color are the consumer's,
  as for `Color`. A style reference alone (`a:lnRef`) stays raw in `Picture.line`.
- `Picture.effects` names the picture's effects in file order: the blip's (`grayscl`,
  `alphaModFix`, ...), the artistic effects and corrections of `a14:imgProps`, and those of the
  shape's `a:effectLst` or `a:effectDag` (`outerShdw`, `glow`, `reflection`, `softEdge`, ...).
- `VmlShape.textbox` (`v:textbox`'s attributes, such as `inset`) and `VmlShape.client_data`
  (each `x:ClientData` child by name, `MoveWithCells`, `SizeWithCells`, `TextHAlign`,
  `TextVAlign`, `AutoFill`, `Locked`, `LockText` and the rest, to its text as written).

### Changed
- `patch` writes an error Excel keeps in a rich value as Excel writes it: `#VALUE!` with a rich
  value of structure `_error` behind the cell's `vm`, whose `errorType` and `subType` read back
  as the same pair (capture `error_kinds`): every newer error, `ErrorCode("#VALUE!", 1)` and
  `ErrorCode("#VALUE!", 17)`, `ErrorCode("#CALC!", 15)`, and `ErrorCode.BUSY`. It wrote them as a
  plain `#VALUE!`, which reads back as `ErrorCode.VALUE`. The seven classic errors,
  `#GETTING_DATA` and `ErrorCode("#BUSY!", 0)` are still written as their text. A file without
  rich values gains `xl/metadata.xml` and the `xl/richData/` parts, as Excel writes them, with
  their relationships and content types; in a file that has them, every record, structure and
  index stays as it is, one record a pair is appended after them, and an `_error` structure of
  `errorType` and `subType` is reused. Excel opens such files without a repair and shows each
  error, on both platforms (capture `rich_write`).

### Fixed
- A conditional format's base rule joins its extension rule when their `x14:id` differ only in
  case, as Excel joins them on both platforms (sheetpeek's capture `cf_package`, groups
  `id_exact` and `id_case`:
  https://github.com/sheetmill/sheetpeek/blob/d47ec89265ace7d38188608291d5d00562555ccc/tests/captures/cf_package.tsv
  and its Windows twin); such a rule read as its 2007 half alone.
- A sheet with two `<ext>` elements under the conditional-formatting extension's URI is refused,
  by `check` and when its conditional formats are read, as Excel refuses it on both platforms,
  the second empty or not (capture `cf_ext_twice`); `patch` refuses to write such a sheet. It
  was read as one list of extension rules.
- A rich value whose `errorType` is past 25, negative, or not an integer (`x`, nothing, `3.0`,
  `1e1`) reads as `ErrorCode("#VALUE!", 1)`, as Excel shows it on both platforms (capture
  `error_kinds`); it read as the `#VALUE!` the cell caches, `ErrorCode.VALUE`. An `errorType`
  written with a leading zero or a `+` (`03`, `+3`) reads as its integer, as Excel reads it.

## [0.6.0] - 2026-11-28

A dependent pinned to `xlio==0.5.*` moves to `xlio==0.6.*`: `ErrorCode` is no longer a `str`
(Changed, below).

### Changed
- `ErrorCode` is no longer a `str` or an enum: an error value is the pair Excel identifies it by
  while the workbook is open, its shown text (`ErrorCode.text`, and `str()`) and its
  `ERROR.TYPE` number (`ErrorCode.error_type`), since one text can stand for two errors (a rich
  value of `errorType` 14 shows `#CALC!` with `ERROR.TYPE` 15, a `FILTER` that matches nothing
  gives `#CALC!` with 14; captures `error_kinds` and `errors`). It no longer equals its text:
  `ErrorCode.NA == "#N/A"` is false; compare with `ErrorCode.NA`, or compare `str(value)`. It is
  immutable and hashable, equal only to an `ErrorCode` with the same pair; a package with its
  own error type converts with `Type(e.text, e.error_type)`. The constants are the usual pair of
  each text (`NA` is `("#N/A", 7)`, `BUSY` is `("#BUSY!", 16)`); any other pair is made with
  `ErrorCode(text, error_type)`, which takes one of the constants' texts and a non-negative
  `int` and raises `ValueError` otherwise. `ErrorCode(text)` gives the usual pair. The class can
  no longer be iterated or indexed: a constant is its class attribute (`ErrorCode.NA`, in place
  of `ErrorCode["NA"]`); to check a text, `ErrorCode(text)` gives its usual pair or raises
  `ValueError` for a text xlio does not know; there is no public list of the constants, and the
  API page lists them. `repr()` names the constant (`ErrorCode.NA`) or shows the pair
  (`ErrorCode('#CALC!', 15)`).
- Cells read the pair Excel holds (capture `error_kinds`, the same on the Mac and on Windows):
  `#BUSY!` written as text in a `<v>` is `ErrorCode("#BUSY!", 0)`, a rich value of `errorType`
  14 is `ErrorCode("#CALC!", 15)`, 16 is `ErrorCode("#VALUE!", 17)`, 18 with a `subType` other
  than 1 is `ErrorCode("#UNKNOWN!", 19)`, and 0, 1, 5, 20 and 22 to 25 are
  `ErrorCode("#VALUE!", 1)`; every other form `error_kinds` holds reads as the usual pair of the
  text it read before.
  A CSV field is the usual pair of its code (a `#BUSY!` field is `ErrorCode.BUSY`), as captured
  for the newer codes, `#GETTING_DATA`, `#N/A` and `#DIV/0!`; the other classic codes, not yet
  captured as fields with their `ERROR.TYPE`, read the same way.
  `CellMetadata.value_errors` holds the same pairs. An `errorType` above 25 or not a number is
  not captured and reads as the cached `#VALUE!`, as before.
- `patch` writes an error as its text when Excel reads that text back as the same pair (the
  seven classic codes, `#GETTING_DATA` and, new, `ErrorCode("#BUSY!", 0)`) and every other pair
  as `#VALUE!`, `ErrorCode.BUSY` included. A formula cell's cached error is left as it is only
  when the new value is the same pair.

### Removed
- `ErrorCode.EXTERNAL`: no captured form opens as it (written in a `<v>`, the file is refused;
  no rich `errorType` from 0 to 25 shows it; a `#EXTERNAL!` CSV field stays text), so it has no
  `ERROR.TYPE`; `ErrorCode("#EXTERNAL!")` raises `ValueError`.

### Fixed
- A workbook with an error rich value of `errorType` 21 is refused, as Excel refuses it (capture
  `error_kinds`, on the Mac and on Windows); its cell read as the `#VALUE!` it caches.
- A cell font's size written as the 17 significant digits of a double (`10.199999999999999`, the
  double nearest 10.2, as a serializer of doubles writes it) reads as the twentieth of a point
  Excel holds, 10.2; it read 10.15, cut from the decimal text. The size is cut down from the
  double the text reads as, as Excel for Windows gives a cell's `Font.Size` while the workbook
  is open (a Windows capture, `font_doubles`, not yet verified on the Mac); every twentieth
  still reads as itself.
- `CAPTURING.md` says that only the captures kept directly in `tests/captures/` are from Excel
  for Mac; it said every capture there was, though its folder `tests/captures/windows/` holds
  those from Excel for Windows.

## [0.5.0] - 2026-11-27

A dependent pinned to `xlio==0.4.*` moves to `xlio==0.5.*`. `read_csv` now reads a file as
Excel for Windows opens it unless given `platform="mac"`. Several readings of xlsx files change
where Excel shows a value other than the one it writes when it saves (Fixed, below); `xlio.open`
and `xlio.check` take no platform.

### Changed
- `read_csv` follows Excel for Windows by default. A caller that passes no `platform` now reads
  a file without a byte order mark as Windows-1252 where it read Mac Roman (a byte from 0x80 up
  reads as another character: 0x80 is `€`, not `Ä`), and gets a workbook whose font is Aptos
  Narrow 11 where it was 12. Every other reading is the same on both platforms. To keep the
  earlier reading, pass `platform="mac"`.
- `TextOptions.fallback_encoding` defaults to `None`, the platform's code page (Mac Roman on the
  Mac, Windows-1252 on Windows); a codec given still wins.

### Added
- `read_csv(..., platform=None)` reads a text file as Excel for Windows or Excel for Mac opens
  it: `"windows"`, `"mac"`, or an object whose `name` is one of them (such as
  `xlformat.Platform.MAC`); `None` is `"windows"`. On Windows a file without a byte order mark
  reads as Windows-1252, its five undefined bytes (0x81, 0x8D, 0x8F, 0x90, 0x9D) as the code
  points of the same value, and the workbook's font is Aptos Narrow 11 (12 on the Mac).
  Everything else reads the same on both, as the capture `csv_open` and its Windows twin show.
- `SECURITY.md`: what a security problem in xlio is (reading xlsx and CSV files, untrusted
  ones included, and the writer), how to report one privately, where a problem in another
  sheetmill package goes, and which versions receive fixes; the README links it.

### Fixed
- A cell holding an error rich value of `errorType` 14 reads as `ErrorCode.CALC` (`#CALC!`), as
  Excel shows it while the workbook is open (capture `errors_shown`); it read as 0, which is what
  Excel writes when it saves the file. Excel's `ERROR.TYPE` gives 15 for it, against 14 for
  `errorType` 13; the reading keeps only the text, so the two read the same.
- `read_csv` reads a field holding one of the newer error codes (`#SPILL!`, `#CALC!`,
  `#FIELD!`, `#BLOCKED!`, `#CONNECT!`, `#BUSY!`, `#UNKNOWN!`, `#PYTHON!`, `#TIMEOUT!`) as that
  error, and `#GETTING_DATA` as `#GETTING_DATA`, as Excel shows them while the workbook is open,
  on both platforms (capture `csv_errors` and its Windows twin). It read them as `#VALUE!` and
  `#N/A`, which is what Excel writes when it saves the file.
- A row with a custom height of 0 (`ht="0"`, or an empty `ht`) and a column range with a custom
  width of 0 (a width that does not parse included) read as hidden (`RowFormat.hidden`,
  `ColumnRange.hidden`), as Excel shows them while the workbook is open (capture `live_reads`);
  they read as not hidden unless written so.
- A cell font's size (`Font.size` of the styles' fonts) is cut down to twentieths of a point, as
  Excel holds it while the workbook is open: 12.34 reads 12.3, 409.56 reads 409.55 (a Windows
  capture, `font_sizes`, not yet verified on the Mac). It read as written; the text stays in
  `Font.raw_size`. Run and differential format sizes are unchanged.
- A cell holding an error rich value of `errorType` 18 with `subType` 1, as Excel saves
  `#PYTHON!`, reads as `ErrorCode.PYTHON`, as Excel shows it when it opens the file (capture
  `errors_saved`); it read as `#UNKNOWN!`, which `errorType` 18 with `subType` 0 still reads as.
- A field of a whole number of euros, the sign before or after it (`€5`, `5€`), is a number
  with Excel's euro format (`[$€-2]\ #,##0` and `#,##0\ [$€-1]`, each with its red negative
  section), as Excel reads it on both platforms; xlio left it text. Other euro forms are not
  captured and stay text.
- `Sheet.formulas()` on a file openpyxl wrote: its formula cells, whose empty value is written
  `<v />`, are read the quick way, as an Excel-written file's are, and no longer slower than
  `Sheet.cells()`. The items are the same.

## [0.4.0] - 2026-11-20

A dependent pinned to `xlio==0.3.*` moves to `xlio==0.4.*`; nothing it uses changes, so no code
change is needed.

### Added
- `Sheet.formulas()` streams a sheet's formula cells only, in file order, as `FormulaCell`
  records: the row, the column, the `Formula` as `Cell.formula` gives it (the dependent cells of
  a shared formula with their `si` and no text, as `Sheet.cells()` gives them), the `cm` index,
  and whether the cell holds a cached value. No other cell is read and no value or style is
  parsed, so it costs a fraction of `Sheet.cells()`; it refuses what `Sheet.cells()` refuses in
  the cells it reads (a part that is not well-formed, a formula cell off the sheet, an `si` that
  is not a number, a `cm` past the metadata table, more cells than `ReadLimits.max_cells`).
- `Sheet.drawing_id`, `Sheet.legacy_drawing_id`, `Sheet.picture_id` and `Sheet.table_ids`: the
  relationship ids the sheet's `<drawing>`, `<legacyDrawing>`, `<picture>` and `<tableParts>`
  name, so a relationship no element names is not taken for one.
- `Workbook.closed`: true once the workbook is closed (`close()`, or the end of a `with` block),
  as a file's `closed` is, for a caller that reads a workbook it was given later.

## [0.3.2] - 2026-11-19

### Fixed
- A border side written both ways now reads as Excel keeps it: `Border.left` is the `<start>`
  side and `Border.right` the `<end>` side when the border has one, and `<left>` and `<right>`
  otherwise. xlio read `<left>` and `<right>` first. A border that writes `<left>` before
  `<start>`, or `<right>` before `<end>`, is now refused, as Excel refuses the file.
- A column width from 1e30 to 7e305, of either sign, now reads as one point
  (`ColumnRange.width` 0.1), as Excel keeps it; xlio read it as 0, a hidden column. From 8e305
  it is still 0.
- A `baseColWidth` of 255 now reads as 10 (`SheetFormat.base_col_width`), the columns of 10
  characters Excel shows; xlio read 255.
- A font size past 409 and below 409.6 (409.5, for example) in the styles' fonts now opens with
  that size, as Excel opens it; xlio refused the file. 409.6 and past are refused.
- Text written in a `<t>` before rich-text runs is now a run of its own without properties,
  first (`RichString.runs`), as Excel keeps it; xlio left it out of the runs. A string with a
  `<t>` after a run, shared or inline, is now refused, as Excel refuses the file.
- `ColumnRange.width`'s docstring now says that the width it derives assumes a Normal font of
  Calibri 11 (a 6-point digit), and that `ColumnRange.raw_width` is the value stored.

## [0.3.1] - 2026-11-17

### Fixed
- `Sheet.rows` now includes a `<row>` that holds no cell and sets nothing (`<row r="3"/>`), with
  an empty `RowFormat` (every field its default): Excel counts such a row, and xlio left it out.
  Rows that set anything read as before.

## [0.3.0] - 2026-11-16

### Added
- `xlio.read_csv()` reads a delimited text file as Excel for Mac opens it (File > Open, en_US)
  into the same `Workbook` an xlsx file gives: one sheet named after the file, Excel's
  conversions with the number formats it assigns (numbers cut to 15 digits, thousands,
  currency, percentages, fractions, dates with two-digit years from 1950 to 2049, times,
  booleans, errors), formulas as formula cells without a cached value, its encoding detection
  (a UTF-8 or UTF-16 little-endian byte order mark, else Mac Roman) and its splitting of rows
  and fields. `CsvOptions` (and `CsvOptions.tsv()`), on its base `TextOptions`, set the
  encoding (and `fallback_encoding`, the encoding of a file without a byte order mark,
  `"mac_roman"` by default), the conversions (`"excel"`, `"keep"` as "Don't Convert" gives,
  `"none"`), formulas as text, the date a date without a year takes, the sheet's name, the
  delimiter and the quote. The workbook's parts are the ones
  xlio builds for it, and `patch()` refuses a CSV source.
- `SheetProperties.show_outline_symbols` (`outlinePr showOutlineSymbols`), and
  `SheetProperties.show_outline_symbols_text` and `SheetView.show_outline_symbols_text`: the
  attribute as written, `None` when the file leaves it out, so a reader can tell a stated value
  from the default.
- `ReadLimits.max_text_bytes` bounds a text file's size (16 GiB by default; 32 MiB in
  `ReadLimits.UNTRUSTED`, which keeps reading one under about 0.6 GiB of memory).

### Changed
- A styles part Excel refuses (a font size, a font color it does not take) is refused when the
  styles are read (`Workbook.styles`, and `check()`, as before), no longer when only a sheet's
  cells are read: `Sheet.cells()` raised `PackageError` for it in 0.2.0, since it read the
  styles whole; it now reads only their number of cell formats.
- A file that is not a zip archive is refused with a message that points at `read_csv()`
  (still a `PackageError`).
- Reading cells is faster (about 15% on many small workbooks): a cell's style index is read
  through a cache of the texts met, the rarer cells (runs, rich values, errors) take a separate
  path, and a sheet's head (views, properties) no longer reads the sheet's relationships.

## [0.2.0] - 2026-11-16

### Changed
- `patch(full_calc_on_load=False)` removes a `fullCalcOnLoad` request the file holds, as Excel
  removes it when it saves a file. In 0.1.0 it left the request in place.

### Fixed
- `Sheet.cells()` reads an Excel 4.0 macro sheet's cells as Excel reads them, as it reads a
  worksheet's, where 0.1.0 raised `ValueError`; `check()` reads macro sheets whole too. Dialog
  sheets still raise.
- A macro sheet whose root element is in SpreadsheetML's namespace, rather than Excel's
  `xm:macrosheet`, reads without its columns, rows and cells, as Excel opens it.
- A character outside the Basic Multilingual Plane written as an escaped surrogate pair
  (`_xD83D__xDE00_`) reads as one character (U+1F600), as Excel reads it, not as two lone
  surrogates that no encoding can write. A lone escaped surrogate is still read as one
  character, as Excel holds it.
- Outline levels read as Excel reads them: a row's or column's `outlineLevel` is kept modulo 8
  (9 reads as 1), and one that is not decimal digits (`-1`, `1.5`, `+2`) reads as no level; a
  sheet's `outlineLevelRow` or `outlineLevelCol` of 8 to 255 is refused (`PackageError`, and by
  `check()`), as Excel refuses it, and one that is not decimal digits reads as 0.
- `patch()` leaves a formula cell untouched, `vm` included, when its new value is the error
  its rich value already stands for (`#CALC!`, say), so Excel's own record of it stays; any
  other new value still drops the `vm`.

## [0.1.0] - 2026-11-15

### Added
- The xlsx reader and surgical writer, extracted from xlrecalc (where they are private) to be
  shared by the sheetmill packages.
- `xlio.open()` returns a `Workbook`: every sheet with its kind and state (`Sheet.kind`,
  `Sheet.state`), defined names, calculation settings, the date system, dynamic-array and
  rich-value metadata, and whether the file is a template or macro-enabled. `Sheet.cells()`
  streams a worksheet's cells, optionally within a range, each with its value, type, formula,
  style index and metadata indexes.
- Values are read as Excel reads them: a subnormal number reads as 0; a cell with an error rich
  value behind its `vm` reads as the error Excel shows (`#SPILL!`, `#CALC!`, `#FIELD!`,
  `#CONNECT!`, `#BLOCKED!`, `#UNKNOWN!`, `#BUSY!`, `#TIMEOUT!`, by its `errorType`), whatever
  the cell caches, and type 14 as the number 0, as Excel saves it; errors are `ErrorCode`
  values (a `str` enum holding every error Excel defines). A file with an error code written
  as text that Excel refuses there (any but the first seven, `#GETTING_DATA` and `#BUSY!`), or
  a rich-value error type it refuses, is refused. Numbers too long or too large for any
  attribute are bounded, never an error.
- `Workbook.parts` gives every part of the package raw (bytes, stream or element tree), with
  its content type, and `Relationship` records for any part's relationships. `xlio.ns` holds
  the namespace, relationship-type and extension-URI constants, with extension URIs in the
  exact case Excel matches.
- `xlio.patch()` writes changed cells (cached formula results, constants, formulas, array
  ranges) into a copy of a workbook, every other part copied byte for byte; it takes Python
  values (`CellEdit`, `ArrayFill`). A cell given a new value loses its `vm`, since Excel shows
  the rich value a `vm` points to rather than the value beside it.
- `xlio.check()` checks that Excel would open a package as it is, without a repair, for a
  file handed to another reader: every part's size, checksum and DTD, then every worksheet
  read whole (structure, cells, drawing anchors, conditional formats). It costs about as much
  as reading every cell; `xlio.open()` stays lazy. It refuses the font sizes and font colors
  Excel refuses (a theme index past the theme's 12 colors), as the styles do. A known limit:
  formulas are not parsed, so a file Excel repairs for a formula that does not parse passes.
- `ReadLimits.max_total_bytes` counts each part once, however often it is read.
- `ReadLimits.max_cells` bounds the grid area one read of a worksheet covers, and
  `ReadLimits.UNTRUSTED` is a preset for files from people the caller does not trust.
- The package checks refuse an OLE compound file (an `.xls` workbook or a password-protected
  xlsx) and a binary `.xlsb` workbook with a message saying so, and check every part's stated
  size against the limits before anything is read.
- A sheet's structure: `Sheet.properties` (tab color, outline directions, code name),
  `Sheet.views` (zoom, gridlines and their color, headings, zeros, panes, selections, the
  active cell as a `CellRef`, taken as Excel takes it, with the text as written kept; a
  selection for a pane the view does not have is refused, as Excel refuses it),
  `Sheet.format` (default sizes) and `Sheet.columns`, read from the part's head up to its
  cells; `Sheet.rows`, gathered by a whole pass of `Sheet.cells()` (otherwise one
  pass that skips the cells); `Sheet.merges` and `Sheet.hyperlinks` with their external
  targets. A head record written after the cells is refused by the pass, as Excel refuses
  it.
- Sizes are read as Excel reads them: a column width is kept in points modulo 65,536 (a
  negative width wraps; NaN and infinity are 0), a row height is its magnitude and wraps past
  409.5, and the defaults Excel refuses (`defaultColWidth` of 300, `defaultRowHeight` of NaN)
  are refused; the text as written stays beside each (`raw_width`, `raw_height`). A width
  that is not a number is 0 and an empty height is 0; a column range Excel refuses (a `min`
  that is not a number, or past `max`) is refused.
- Attribute values Excel never writes are read as Excel reads them: a color's `rgb` of fewer
  than eight digits, or not hex, and a tint outside -1 to 1; a `textRotation` past 255; a
  rich-text run's font size (clamped to 1 to 409.55) and a differential format's (refused
  at 0 or past 409.55, also by `check()`). A cell whose style, cell-metadata or
  value-metadata index is past its table is refused, as Excel refuses it.
- `Workbook.theme` (color scheme, with Excel's theme index order, and font scheme),
  `Workbook.styles.indexed_colors` (a custom palette), `Workbook.views` and
  `Workbook.properties`.
- `unparsed` on `Workbook` and `Sheet`: every element xlio does not model, whole, so nothing is
  dropped without a trace.
- `Workbook.styles` in full: custom number formats, fonts, pattern and gradient fills,
  borders, cell formats with their font, fill, border, alignment, protection and named style
  resolved (an index that leads nowhere is `None`), named styles and differential formats.
  A font size is its magnitude, and a size outside 1 to 409 is refused, as Excel refuses it.
- Tables and filters: `Sheet.tables` (each table part with its columns, totals, calculated
  formulas, style options, filter and sort), `Sheet.autofilter` (values, date groups, custom,
  top 10, dynamic, color and icon filters, button settings) and `Sheet.sort_state`. An absent
  table style option is off, as Excel draws it.
- Table styles: `Styles.table_styles` (the workbook's own, with their differential formats
  resolved) and `Styles.table_style(name)`, which falls back to `xlio.presets`: Excel's 144
  built-in table and pivot table styles from ECMA-376, shipped as data with Ecma
  International's notice (`NOTICE`).
- Conditional formats: `Sheet.conditional_formats`, every rule typed (cell value, expression,
  text, blank, error, date, top and bottom, average, unique and duplicate rules, color scales,
  data bars, icon sets) with its formulas and its differential format, and each rule Excel 2010
  extended joined with its extension rule by `x14:id` (`Rule.x14`: data bar borders, direction,
  negative colors and axis, new and custom icon sets). Rules that exist only in the extension are
  formats of their own. The extension is read only under the URI Excel reads, compared exactly.
  `Sheet.extensions` lists every `extLst` entry with its URI as written. A format whose
  `sqref` is not a list of cells and ranges is dropped, as Excel drops it; one of a type
  outside the schema or with a `dxfId` past the table, which Excel repairs, is refused by
  `check()`.
- Drawings: `Sheet.drawing` gives the sheet's anchored objects in z-order (file order, across
  anchor kinds and through `AlternateContent`, whose branch is chosen as Excel is captured
  choosing it and kept raw beside), each with its anchor in EMU, kind, name, alternative text
  and hidden flag; pictures with their image part and content type, SVG image, crop, rotation,
  flips and outline, and a linked picture's target, which is never followed. A two-cell anchor
  that ends before it starts, by whole cells on either axis, is read as Excel repairs it (its
  corners swapped on that axis, `Anchor.repaired`) and refused by `check()`; offsets reversed
  within one cell are kept, as Excel keeps them.
  `Sheet.background` gives the background picture's part.
- VML: `Sheet.legacy_drawing` gives the VML part's bytes and its shapes (note boxes, form
  controls) read by a bounded extractor, since VML is often not well-formed XML: the anchor,
  visibility, cell, style, fill, stroke and shadow. `ReadLimits.max_vml_bytes` bounds it.
- Notes and threaded comments: `Sheet.comments` (cell, author, rich text),
  `Sheet.threaded_comments` (thread, author, date, resolved) and `Workbook.persons`.
- Printing: `Sheet.row_breaks` and `Sheet.column_breaks`, `Sheet.page_setup` (paper, orientation,
  scale and fitting, page numbers, margins, print options, headers and footers), and
  `Sheet.print_area` and `Sheet.print_titles` from the defined names scoped to the sheet by its
  place in `<sheets>` as written (`Sheet.position`: hidden sheets and sheets without a part
  count, as `localSheetId` and `activeTab` count them), each range as written, with the reason
  a part was not usable (`#REF!`, a formula, another sheet's range).
- `Workbook.external_links`: the parts of the workbook's links to other workbooks.
- Rich values: `Workbook.rich_values` gives the rich value behind each value-metadata index (a
  cell's `vm`): a picture placed in a cell as an `ImageValue` (its image part, alternative
  text, origin and sizing as stored; the cell itself caches `#VALUE!`), anything else (data
  types, errors) as a raw `RichValue`.
- Rich text: `Workbook.rich_strings` (runs with their fonts, phonetic guides and their
  properties) and `Sheet.cells(rich=True)`, which gives shared and inline strings their runs
  (`Cell.rich`); `Cell.phonetic` for the `ph` flag.
- Each rule read from Excel's behavior rests on a capture from Excel for Mac, with its probe
  (`CAPTURING.md`), and the tests read workbooks Excel saved.

[Unreleased]: https://github.com/sheetmill/xlio/compare/v0.13.0...HEAD
[0.13.0]: https://github.com/sheetmill/xlio/compare/v0.12.0...v0.13.0
[0.12.0]: https://github.com/sheetmill/xlio/compare/v0.11.0...v0.12.0
[0.11.0]: https://github.com/sheetmill/xlio/compare/v0.10.1...v0.11.0
[0.10.1]: https://github.com/sheetmill/xlio/compare/v0.10.0...v0.10.1
[0.10.0]: https://github.com/sheetmill/xlio/compare/v0.9.0...v0.10.0
[0.9.0]: https://github.com/sheetmill/xlio/compare/v0.8.0...v0.9.0
[0.8.0]: https://github.com/sheetmill/xlio/compare/v0.7.0...v0.8.0
[0.7.0]: https://github.com/sheetmill/xlio/compare/v0.6.0...v0.7.0
[0.6.0]: https://github.com/sheetmill/xlio/compare/v0.5.0...v0.6.0
[0.5.0]: https://github.com/sheetmill/xlio/compare/v0.4.0...v0.5.0
[0.4.0]: https://github.com/sheetmill/xlio/compare/v0.3.2...v0.4.0
[0.3.2]: https://github.com/sheetmill/xlio/compare/v0.3.1...v0.3.2
[0.3.1]: https://github.com/sheetmill/xlio/compare/v0.3.0...v0.3.1
[0.3.0]: https://github.com/sheetmill/xlio/compare/v0.2.0...v0.3.0
[0.2.0]: https://github.com/sheetmill/xlio/compare/v0.1.0...v0.2.0
[0.1.0]: https://github.com/sheetmill/xlio/releases/tag/v0.1.0
