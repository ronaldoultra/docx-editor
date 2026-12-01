# Spec Delta

## Purpose

Defines how the engine draws a chart drawing of an opened document on the page and in exports: which charts it draws, how they look, and how it refuses the charts it does not draw, so the existing chart chrome can show.

## ADDED Requirements

### Requirement: Supported charts paint on the page

The engine SHALL draw a classic chart drawing (`c:chart`) whose chart part holds one plot of a supported type, on one category axis and one value axis, or on no axis for pie and doughnut. The supported types are `c:barChart`, `c:lineChart`, `c:areaChart`, `c:pieChart`, `c:doughnutChart`, and `c:scatterChart`, each 2D. The chart SHALL paint inside the drawing extent.

#### Scenario: A column chart paints

- **GIVEN** a document with an inline `c:barChart` with `c:barDir` `col`, three series, and four categories
- **WHEN** the document opens
- **THEN** the page shows twelve columns, the axes, the gridlines, and the legend inside the drawing extent
- **AND** the page does not show the chart placeholder

#### Scenario: The chart summary reports a drawn chart

- **WHEN** the engine draws a chart
- **THEN** the drawing's chart summary has `shownAs` `chart`

#### Scenario: A floating chart paints at its anchor

- **GIVEN** a chart in a `wp:anchor` drawing with square wrapping
- **WHEN** the document opens
- **THEN** the chart paints at the anchored position and the text wraps around its extent

### Requirement: Grouping and direction follow the chart part

The engine SHALL place the data points by `c:barDir`, `c:grouping`, `c:gapWidth`, and `c:overlap` for a bar chart, and by `c:grouping` for line and area charts. A stacked grouping SHALL stack the series in series order. A percent stacked grouping SHALL scale each category to 100%.

#### Scenario: A bar chart lays out horizontally

- **WHEN** a `c:barChart` has `c:barDir` `bar`
- **THEN** the bars extend horizontally from the value axis origin, with the categories on the vertical axis

#### Scenario: A stacked column chart stacks the series

- **GIVEN** a `c:barChart` with `c:grouping` `stacked`, and the values 2 and 3 for one category
- **THEN** the second series column starts where the first column ends and reaches the value 5

#### Scenario: A percent stacked area chart fills to 100%

- **WHEN** an `c:areaChart` has `c:grouping` `percentStacked`
- **THEN** the top edge of the last series is at 100% for each category, and the value axis labels show percents

### Requirement: Pie and doughnut charts

The engine SHALL draw a pie chart as slices of the first series, in point order, clockwise from `c:firstSliceAng`. A doughnut chart SHALL draw a ring for each series, with the hole size from `c:holeSize`. A point `c:explosion` SHALL move its slice out from the center.

#### Scenario: Pie slices match the values

- **GIVEN** a pie chart with the values 1, 1, and 2
- **THEN** the slices have the angles 90, 90, and 180 degrees

#### Scenario: Doughnut hole

- **GIVEN** a doughnut chart with `c:holeSize` 50
- **THEN** the hole diameter is half the outer diameter of the chart

### Requirement: Scatter charts

The engine SHALL draw a scatter chart with x values from `c:xVal` and y values from `c:yVal`, on two value axes. `c:scatterStyle` and the series `c:marker` and `c:spPr` SHALL choose markers, straight lines, or smooth lines.

#### Scenario: Scatter with markers only

- **WHEN** a scatter series has markers and its line has `a:noFill`
- **THEN** the page shows one marker for each point and no line between them

### Requirement: Axis scale follows the Office rule

For an axis without `c:min`, `c:max`, or `c:majorUnit`, the engine SHALL compute each missing value with the automatic scale rule of Office, from the plotted data. An authored `c:min`, `c:max`, `c:majorUnit`, `c:orientation`, or `c:crosses` SHALL override the rule.

#### Scenario: Automatic value axis

- **GIVEN** a column chart with values from 0 to 4.3
- **THEN** the value axis runs from 0 to 5 with a major unit of 1

#### Scenario: Authored bounds win

- **GIVEN** a value axis with `c:min` 10 and `c:max` 20
- **THEN** the axis runs from 10 to 20 for any data

#### Scenario: Reversed category axis

- **WHEN** a category axis has `c:orientation` `maxMin`
- **THEN** the first category paints at the far end of the axis

### Requirement: Number formats of labels

The engine SHALL format axis tick labels and data values with the `c:numFmt` code of the axis or the cached `c:formatCode` of the series. It SHALL support general, fixed decimals, thousands separators, percent, and literal prefix and suffix text. It SHALL use the general format for any other code.

#### Scenario: Percent axis labels

- **WHEN** a value axis has `c:numFmt` with `formatCode` `0%`
- **THEN** the tick value 0.25 shows as `25%`

#### Scenario: Unsupported format code

- **WHEN** a format code has a date, a fraction, or a condition section
- **THEN** the label uses the general format and the chart still paints

### Requirement: Title, legend, axis labels, and gridlines

The engine SHALL draw the chart title, the legend at `c:legendPos`, the tick labels and titles of each visible axis, and the major gridlines. It SHALL not draw an element that `c:delete` hides or that the chart part omits. When the chart has no `c:manualLayout`, the plot area SHALL take the space the title, legend, and axis labels leave.

#### Scenario: Legend at the right

- **WHEN** a chart has `c:legendPos` `r`
- **THEN** the legend paints at the right of the plot area with one entry and color key for each series

#### Scenario: Deleted legend

- **WHEN** the chart part has no `c:legend`
- **THEN** the plot area takes the full width of the chart

#### Scenario: Auto title of a one-series chart

- **GIVEN** a chart with one series, `c:autoTitleDeleted` `0`, and a `c:title` without text
- **THEN** the title shows the series name

### Requirement: Colors and lines follow the chart part and theme

A series, point, axis, gridline, or chart area SHALL take the fill and line of its `c:spPr`. A series or point without a fill SHALL take the Office default: the theme accents `accent1` to `accent6` in series order, then darker and lighter variants of the accents. A pie or doughnut point SHALL take the colors in point order when `c:varyColors` is on.

#### Scenario: Default series colors

- **GIVEN** a column chart with seven series and no `c:spPr` on any series
- **THEN** series 1 to 6 paint in `accent1` to `accent6` of the theme, and series 7 paints in a darker variant of `accent1`

#### Scenario: Explicit point color

- **WHEN** a `c:dPt` of a series has a solid fill
- **THEN** that point paints in that fill and the other points keep the series fill

### Requirement: Chart text uses the document text pipeline

The chart text SHALL paint with the same shaping and font resolution as the document text, at the size and font of its `c:txPr` or `c:rich`, and the theme fonts by default. The chart text SHALL be read-only: the caret and the selection SHALL not enter it.

#### Scenario: Theme font in chart text

- **GIVEN** a chart text without an explicit font, in a document whose theme minor font is Calibri
- **THEN** the text paints in Calibri, or in its metric-compatible substitute

#### Scenario: Chart text is not editable

- **WHEN** the user clicks on the chart title
- **THEN** the chart drawing is selected and the caret does not enter the title

### Requirement: Unsupported charts keep their fallback

The engine SHALL not draw a chart outside the supported set. For such a chart, the engine SHALL show its `mc:Fallback` content when that paints, and otherwise the chart placeholder, as before this change. A chart part that is missing or not valid SHALL be handled the same way.

#### Scenario: 3D chart keeps its placeholder

- **WHEN** a document has a `c:bar3DChart` and no fallback picture
- **THEN** the page shows the chart placeholder and the summary has `shownAs` `placeholder`

#### Scenario: Combination chart keeps its fallback picture

- **WHEN** a chart part has a `c:barChart` and a `c:lineChart` in one plot area, and the drawing has a fallback picture
- **THEN** the page shows the fallback picture

#### Scenario: Chartex chart is not drawn

- **WHEN** a drawing holds a `cx:chart`
- **THEN** the page shows its fallback or its placeholder

### Requirement: File data is bounded

The engine SHALL treat each chart value as untrusted. It SHALL bound the number of series, points, and painted vertices of a chart, and the length of label text and format codes. It SHALL skip a value that is not a finite number. A chart past a bound SHALL keep its fallback or placeholder. A failure in the renderer SHALL not stop the document from opening.

#### Scenario: Too many points

- **WHEN** a chart has more points than the engine bound
- **THEN** the chart shows its fallback or its placeholder and the rest of the document paints

#### Scenario: Value that is not a number

- **WHEN** a cached point value is `NaN`, `INF`, or text
- **THEN** that point is a blank point and the other points paint

#### Scenario: No external data

- **WHEN** a chart part names an embedded workbook or an external data source
- **THEN** the engine draws only from the cached values and does not read or fetch that source

### Requirement: Chart edits paint again

After a chart data, type, or format edit, the page SHALL show the chart from the edited chart part. Undo SHALL show the chart from before the edit.

#### Scenario: Data edit repaints

- **GIVEN** a drawn column chart
- **WHEN** the user changes a value in the Chart pane
- **THEN** the column of that value changes height, and undo restores it

### Requirement: Exports draw the chart

An export that paints drawings, such as PDF, SHALL draw a supported chart from the same geometry as the page. It SHALL not use the chart fallback picture for a chart the engine draws.

#### Scenario: PDF export of a chart

- **GIVEN** a document with a drawn line chart
- **WHEN** the user exports to PDF
- **THEN** the PDF shows the line chart with its axes, legend, and text

### Requirement: Chart chrome shows when charts paint

When the engine draws charts, the chart chrome SHALL be available in every adapter: Insert > Chart, Edit chart, and the Chart pane, with no adapter change.

#### Scenario: Insert a chart

- **WHEN** the user picks Insert > Chart > Column in the Angular editor
- **THEN** a column chart paints at the caret, and undo removes it
