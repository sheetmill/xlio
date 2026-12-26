# Binary workbooks

`xlio.open` reads a binary workbook (`.xlsb`) as the xlsx file of the same workbook: each binary
part is converted as it is read. `Workbook.format` says which of the two was opened, `"xlsb"` or
`"xlsx"`, by what the file holds and not by its name. What it reads follows Excel's own files: the
same workbooks saved by Excel for Mac and by Excel for Windows in both formats, which xlio reads
alike (captures `binary_twins` and, for pivot tables, slicers and timelines, `binary_pivots`; on
Windows `windows_twins`). Where those files and the format's description,
[\[MS-XLSB\]](https://learn.microsoft.com/en-us/openspecs/office_file_formats/ms-xlsb/), disagree,
xlio follows the files.

## What Excel leaves out

Three things an `.xlsx` holds are not in the `.xlsb` that Excel saves of the same workbook, on
either platform, so xlio does not find them there: a row's flag for showing phonetic guides, the id
of a note (`Comment.uid`), and a form control's properties (`Sheet.controls`), whose shape is still
in `Sheet.legacy_drawing`.

## What is not read

These are listed in the `unparsed` of the sheet, the workbook or the pivot table they belong to, by
the path an `.xlsx` has them at, with their number (`count`); what they hold is not given. Embedded
objects and ActiveX controls are counted one by one. An extension comes with the type of its first
binary record (`record`) and, where xlio knows it, the URI an `.xlsx` has it under (`uri`). A
formula that is not read comes with the cells it stands in, or the ranges its rule is for (`sqref`):

- of a sheet: scenarios, custom views, embedded objects (OLE) and ActiveX controls, the settings of
  data consolidation, custom properties, web publishing, smart tags, and what a version of Excel
  after 2013 adds in an extension of its own
- of the workbook: custom views, the settings of web publishing, smart tags, groups of functions,
  the data model, and the parts of connections, of query tables and of cells mapped to XML
- of a link to another program (DDE or OLE): what it holds (`ddeLink`)
- of a pivot table over a data model or an OLAP source: its hierarchies, measures and sets, and what
  its slicer chooses from

## Read by the specification, not captured

No file Excel saved holds these, so they are read as [MS-XLSB] describes them; Excel may do
otherwise. Each is marked so in the source, where it is read.

- the protection of revisions: `lockRevision` and the password of its own (`revisionsPassword`,
  `revisionsHashValue`)
- a row that shows phonetic guides: Excel leaves the flag out of the `.xlsb`
- page breaks a pivot table makes: `pt`
- who may change a protected range without its password: the security descriptor, which is listed as
  not read
- fonts condensed, extended or of a character set: `condense`, `extend`, `charset`
- a sheet's scrolling, filter and formatting flags: `syncHorizontal`, `filterMode`,
  `enableFormatConditionsCalculation`
- minimized windows: `minimized`
- a sheet calculated on opening: `sheetCalcPr`
- every formula calculated on opening: `fullCalcOnLoad`
- the range an embedded workbook shows: `oleSize`
- a table's row for new data, its cell styles and borders: `insertRow`, `dataCellStyle`,
  `tableBorderDxfId` and others
- a column of a query or of XML, its cell styles: `uniqueName`, `queryTableFieldId`, `dataCellStyle`
  and others
- a total's own formula, a column's array formula: `totalsRowFormula`, `array`
- slicer style elements without data or under the pointer: `hoveredSelectedItemWithData` and others
- a relative indent in a differential format: `relativeIndent`
- a differential format written twice: for two versions of Excel; the later is kept
- the text of a rule only the extension has: `text`
- texts kept in their cell: `inlineStr`
- the functions of an add-in: their names, by the link they are behind
- a reference to a sheet deleted since: `#REF!` for the sheet
- tables of a query or of XML: `tableType`
- a password to change the file: `fileSharing`
- how an extension's rule writes a number: a color scale's or an icon set's, `xm:f`
- a data bar only the extension has, without its values: `showValue`
- the lines of a pivot table's rarer subtotals: `stdDevP`, `varP` and others
- what is selected of a pivot table: `pivotSelection`, which Excel for Mac drops from a file
- a pivot cache of a connection or of scenarios: `connectionId`, `scenario`
- a blank, a truth value or a date gone from the data: an item's `u`; a text's and a number's are
  captured
- the options of a cache of a data model or a database: `backgroundQuery`, `optimizeMemory`,
  `tupleCache`
- a cache's field in a data model or a database: `uniqueList`, `serverField`, `hierarchy` and others
- what a cache's data model supports: `slicerData`, `supportAddCalcMems` and others
- what a pivot cache needs of Excel: `requiredFeature`
- the options of a pivot field in a data model: `hiddenLevel`, `showPropCell`, `dataSourceSort` and
  others
- a page field's member in a data model: `name`, `cap`
- a pivot filter by a member's property, its description: `mpFld`, `iMeasureHier`, `description`
- a measure given twice in a pivot table: `sourceField`, `uniqueName`
- caches that only slicers or timelines use: `x14:pivotCaches`, `x15:timelineCachePivotCaches`
- the workbook's settings for pictures: `defaultImageDpi`, `discardImageEditData`, `accuracyVersion`
- an extension's format in a record of its own kind: `BrtDXF14`, where Excel writes the older record

What Excel does with a damaged binary workbook, and what it refuses in one, is not captured either:
xlio refuses a part it cannot read to its end, and a record shorter than its fields.
