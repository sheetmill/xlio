# API reference

## Reading

```{eval-rst}
.. autofunction:: xlio.open

.. autoclass:: xlio.Workbook
   :members:

.. autoclass:: xlio.Sheet
   :members:

.. autoclass:: xlio.Cell
   :members:

.. autoclass:: xlio.Formula
   :members:

.. autoclass:: xlio.FormulaCell
   :members:

.. autoclass:: xlio.ErrorCode
   :members:
   :undoc-members:

.. autoclass:: xlio.DefinedName
   :members:

.. autoclass:: xlio.CalcProperties
   :members:

.. autoclass:: xlio.CellMetadata
   :members:

.. autoclass:: xlio.RichValue
   :members:

.. autoclass:: xlio.ImageValue
   :members:

.. autoclass:: xlio.BookView
   :members:

.. autoclass:: xlio.WorkbookProperties
   :members:

.. autodata:: xlio.CellType

.. autodata:: xlio.SheetKind

.. autodata:: xlio.SheetState

.. autodata:: xlio.WorkbookKind
```

## A sheet's structure

```{eval-rst}
.. autoclass:: xlio.SheetProperties
   :members:

.. autoclass:: xlio.SheetView
   :members:

.. autoclass:: xlio.Pane
   :members:

.. autoclass:: xlio.Selection
   :members:

.. autoclass:: xlio.CellRef
   :members:

.. autodata:: xlio.PaneName

.. autoclass:: xlio.SheetFormat
   :members:

.. autoclass:: xlio.ColumnRange
   :members:

.. autoclass:: xlio.RowFormat
   :members:

.. autoclass:: xlio.Hyperlink
   :members:

.. autoclass:: xlio.Unparsed
   :members:
```

## Printing

```{eval-rst}
.. autoclass:: xlio.PageBreak
   :members:

.. autoclass:: xlio.PageSetup
   :members:

.. autoclass:: xlio.PageMargins
   :members:

.. autoclass:: xlio.PrintOptions
   :members:

.. autoclass:: xlio.HeaderFooter
   :members:

.. autoclass:: xlio.PrintArea
   :members:

.. autoclass:: xlio.PrintTitles
   :members:
```

## Theme, styles and colors

```{eval-rst}
.. autoclass:: xlio.Theme
   :members:

.. autoclass:: xlio.ColorScheme
   :members:

.. autoclass:: xlio.SchemeColor
   :members:

.. autoclass:: xlio.SchemeFonts
   :members:

.. autoclass:: xlio.FormatScheme
   :members:

.. autoclass:: xlio.EffectStyle
   :members:

.. autoclass:: xlio.Styles
   :members:

.. autoclass:: xlio.CellFormat
   :members:

.. autoclass:: xlio.NamedStyle
   :members:

.. autoclass:: xlio.DifferentialFormat
   :members:

.. autoclass:: xlio.Font
   :members:

.. autoclass:: xlio.PatternFill
   :members:

.. autoclass:: xlio.GradientFill
   :members:

.. autoclass:: xlio.GradientStop
   :members:

.. autodata:: xlio.Fill

.. autoclass:: xlio.Border
   :members:

.. autoclass:: xlio.BorderSide
   :members:

.. autoclass:: xlio.Alignment
   :members:

.. autoclass:: xlio.Protection
   :members:

.. autodata:: xlio.PatternType

.. autodata:: xlio.BorderStyle

.. autodata:: xlio.Underline

.. autoclass:: xlio.Color
   :members:
```

## Protection

```{eval-rst}
.. autoclass:: xlio.SheetProtection
   :members:

.. autoclass:: xlio.WorkbookProtection
   :members:

.. autoclass:: xlio.PasswordHash
   :members:

.. autofunction:: xlio.password_hash
```

## Pivot tables

```{eval-rst}
.. autoclass:: xlio.PivotTable
   :members:

.. autoclass:: xlio.PivotLocation
   :members:

.. autofunction:: xlio.cache_field_names

.. autoclass:: xlio.PivotField
   :members:

.. autoclass:: xlio.PivotItem
   :members:

.. autoclass:: xlio.PivotSortScope
   :members:

.. autoclass:: xlio.PivotFilter
   :members:

.. autoclass:: xlio.CalculatedItem
   :members:

.. autoclass:: xlio.PivotLine
   :members:

.. autoclass:: xlio.DataField
   :members:

.. autoclass:: xlio.PageField
   :members:

.. autoclass:: xlio.PivotStyleInfo
   :members:

.. autoclass:: xlio.PivotCellRegion
   :members:

.. autoclass:: xlio.PivotFormat
   :members:

.. autoclass:: xlio.PivotAreaReference
   :members:

.. autoclass:: xlio.PivotCache
   :members:

.. autoclass:: xlio.PivotSource
   :members:

.. autoclass:: xlio.CacheField
   :members:

.. autoclass:: xlio.FieldGroup
   :members:

.. autoclass:: xlio.GroupRange
   :members:

.. autodata:: xlio.GroupBy

.. autoclass:: xlio.SlicerCache
   :members:

.. autoclass:: xlio.SlicerItem
   :members:

.. autoclass:: xlio.Slicer
   :members:

.. autoclass:: xlio.TimelineCache
   :members:

.. autoclass:: xlio.Timeline
   :members:

.. autodata:: xlio.CacheValue

.. autodata:: xlio.SubtotalFunction

.. autodata:: xlio.ALL_ITEMS
```

## Tables, table styles and filters

```{eval-rst}
.. autoclass:: xlio.Table
   :members:

.. autoclass:: xlio.TableColumn
   :members:

.. autoclass:: xlio.TableStyleInfo
   :members:

.. autoclass:: xlio.TableStyles
   :members:

.. autoclass:: xlio.SlicerStyles
   :members:

.. autoclass:: xlio.SlicerStyle
   :members:

.. autoclass:: xlio.SlicerStyleElement
   :members:

.. autoclass:: xlio.TimelineStyles
   :members:

.. autoclass:: xlio.TimelineStyle
   :members:

.. autoclass:: xlio.TimelineStyleElement
   :members:

.. autoclass:: xlio.TableStyle
   :members:

.. autoclass:: xlio.TableStyleElement
   :members:

.. autodata:: xlio.TableStyleElementType

.. automodule:: xlio.presets
   :members:

.. autoclass:: xlio.AutoFilter
   :members:

.. autoclass:: xlio.FilterColumn
   :members:

.. autoclass:: xlio.DateGroup
   :members:

.. autoclass:: xlio.CustomFilter
   :members:

.. autoclass:: xlio.Top10
   :members:

.. autoclass:: xlio.DynamicFilter
   :members:

.. autoclass:: xlio.ColorFilter
   :members:

.. autoclass:: xlio.IconFilter
   :members:

.. autoclass:: xlio.SortState
   :members:

.. autoclass:: xlio.SortCondition
   :members:
```

## Conditional formats

```{eval-rst}
.. autoclass:: xlio.ConditionalFormat
   :members:

.. autoclass:: xlio.Rule
   :members:

.. autoclass:: xlio.Cfvo
   :members:

.. autoclass:: xlio.ColorScale
   :members:

.. autoclass:: xlio.DataBar
   :members:

.. autoclass:: xlio.IconSet
   :members:

.. autoclass:: xlio.Extension
   :members:

.. autodata:: xlio.CfType

.. autodata:: xlio.CfvoType
```

## Data validation

```{eval-rst}
.. autoclass:: xlio.DataValidation
   :members:
```

## Sparklines

```{eval-rst}
.. autoclass:: xlio.SparklineGroup
   :members:
```

## Drawings, notes and comments

```{eval-rst}
.. autoclass:: xlio.Drawing
   :members:

.. autoclass:: xlio.DrawingObject
   :members:

.. autoclass:: xlio.Anchor
   :members:

.. autoclass:: xlio.Marker
   :members:

.. autoclass:: xlio.Picture
   :members:

.. autoclass:: xlio.DrawingShape
   :members:

.. autoclass:: xlio.DrawingFill
   :members:

.. autoclass:: xlio.DrawingGradientStop
   :members:

.. autoclass:: xlio.DrawingLine
   :members:

.. autoclass:: xlio.LineEnd
   :members:

.. autoclass:: xlio.DrawingShadow
   :members:

.. autoclass:: xlio.ShapeStyle
   :members:

.. autoclass:: xlio.StyleReference
   :members:

.. autoclass:: xlio.FontReference
   :members:

.. autoclass:: xlio.Diagram
   :members:

.. autoclass:: xlio.DiagramShape
   :members:
```

Text in drawings (a shape's text box) is a `TextBody` of `TextParagraph`s and `TextRun`s; a
cell's rich text is a `RichString` of `Run`s.

```{eval-rst}
.. autoclass:: xlio.TextBody
   :members:

.. autoclass:: xlio.TextParagraph
   :members:

.. autoclass:: xlio.TextParagraphProperties
   :members:

.. autoclass:: xlio.TextSpacing
   :members:

.. autoclass:: xlio.TextRun
   :members:

.. autoclass:: xlio.TextRunProperties
   :members:

.. autoclass:: xlio.DrawingColor
   :members:

.. autoclass:: xlio.Alternate
   :members:

.. autodata:: xlio.AnchorKind

.. autodata:: xlio.ObjectKind

.. autodata:: xlio.DrawingFillKind

.. autodata:: xlio.DrawingColorKind

.. autoclass:: xlio.Vml
   :members:

.. autoclass:: xlio.VmlShape
   :members:

.. autoclass:: xlio.VmlTextRun
   :members:

.. autoclass:: xlio.Control
   :members:

.. autoclass:: xlio.FormControl
   :members:

.. autoclass:: xlio.Comment
   :members:

.. autoclass:: xlio.ThreadedComment
   :members:

.. autoclass:: xlio.Person
   :members:
```

## Charts

```{eval-rst}
.. autoclass:: xlio.Chart
   :members:

.. autoclass:: xlio.ChartGroup
   :members:

.. autoclass:: xlio.ChartSeries
   :members:

.. autoclass:: xlio.ChartData
   :members:

.. autoclass:: xlio.ChartMarker
   :members:

.. autoclass:: xlio.ChartTrendline
   :members:

.. autoclass:: xlio.ChartErrorBars
   :members:

.. autoclass:: xlio.ChartAxis
   :members:

.. autoclass:: xlio.ChartTitle
   :members:

.. autoclass:: xlio.ChartFormat
   :members:

.. autoclass:: xlio.ChartLayout
   :members:

.. autoclass:: xlio.ChartDataLabels
   :members:

.. autoclass:: xlio.ChartPoint
   :members:

.. autoclass:: xlio.ChartUpDownBars
   :members:

.. autoclass:: xlio.ChartLegendEntry
   :members:

.. autoclass:: xlio.ChartReference
   :members:

.. autoclass:: xlio.NumCache
   :members:

.. autoclass:: xlio.StrCache
   :members:

.. autoclass:: xlio.MultiLevelStrCache
   :members:

.. autoclass:: xlio.CachePoint
   :members:

.. autofunction:: xlio.chart_template
```

## Rich text

```{eval-rst}
.. autoclass:: xlio.RichString
   :members:

.. autoclass:: xlio.Run
   :members:

.. autoclass:: xlio.PhoneticRun
   :members:

.. autoclass:: xlio.PhoneticProperties
   :members:
```

## Parts and relationships

```{eval-rst}
.. autoclass:: xlio.Parts
   :members:

.. autoclass:: xlio.Relationship
   :members:

.. automodule:: xlio.ns
   :members:
```

## Writing

```{eval-rst}
.. autofunction:: xlio.patch

.. autoclass:: xlio.CellEdit
   :members:

.. autoclass:: xlio.ArrayFill
   :members:

.. autoclass:: xlio.CalculatedColumn
   :members:

.. autodata:: xlio.CellValue

.. autodata:: xlio.CachedValues

.. autodata:: xlio.Translate
```

## Text files

```{eval-rst}
.. autofunction:: xlio.read_csv

.. autoclass:: xlio.CsvOptions
   :members: tsv

.. autoclass:: xlio.TextOptions

.. autoclass:: xlio.ValueOptions

.. autofunction:: xlio.convert_text

.. autoclass:: xlio.TextValue

.. autofunction:: xlio.read_fixed_width

.. autoclass:: xlio.FixedWidthOptions
   :members: from_widths

.. autoclass:: xlio.Field
```

## Limits and errors

```{eval-rst}
.. autofunction:: xlio.check

.. autoclass:: xlio.ReadLimits
   :members: UNTRUSTED

.. autoexception:: xlio.PackageError

.. autoexception:: xlio.LimitError
```

## Editing (`xlio.edit`)

An editing layer over xlio's reading and writing; it may change in any minor release.

```{eval-rst}
.. automodule:: xlio.edit

.. autofunction:: xlio.edit.open

.. autoclass:: xlio.edit.Package
   :members:

.. autoclass:: xlio.edit.Sheet
   :members:

.. autoclass:: xlio.edit.Workbook
   :members:

.. autoclass:: xlio.edit.Styles
   :members:

.. autoclass:: xlio.edit.Chart
   :members:

.. autoclass:: xlio.edit.Change
   :members:

.. autoclass:: xlio.edit.ColumnChange
   :members:

.. autoclass:: xlio.edit.RowChange
   :members:

.. autoclass:: xlio.edit.SheetFormat
   :members:

.. autoclass:: xlio.edit.PageSetupChange
   :members:

.. autoclass:: xlio.edit.PivotRefresh
   :members:

.. autoclass:: xlio.edit.StaleSource
   :members:

.. autoclass:: xlio.edit.NoteBox
   :members:

.. autoclass:: xlio.edit.DrawingBox
   :members:

.. autoclass:: xlio.edit.AddedChart
   :members:

.. autoclass:: xlio.edit.ChartGradient
   :members:

.. autodata:: xlio.edit.TrendlineType

.. autodata:: xlio.edit.ErrorValueType

.. autofunction:: xlio.edit.image_size

.. autofunction:: xlio.edit.image_type

.. autodata:: xlio.edit.Areas
```
