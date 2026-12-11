# Tasks

`core` has no unit tests. Each task verifies its behavior with an Angular spec under `packages/angular/src/lib/objects/` (jsdom, after `bun run build:packages`) that reads the drawing projection or the painted page, or with the Playwright test of group 7. Fixtures come from a new chart DOCX builder (task 1.2) or from the existing `insertChart` and chart edit commands.

## 1. Scaffolding and fixtures

- [ ] 1.1 Create `packages/core/src/store/package/chart-render/` with `index.ts` exporting `renderChart(anchor, extent, context): DrawingGraphicProjection | null` that returns `null`; verify that `bun run build:packages` passes
- [ ] 1.2 Add `packages/angular/src/testing/chart-docx.ts`: a builder for a minimal DOCX with one chart drawing (inline or anchored), its chart part, its relationship, and its content type, from a plot XML string; verify in a spec that the opened document reports a chart summary with `shownAs` `placeholder`
- [ ] 1.3 Capture Word renderings of the fixture charts of groups 3 to 5 (one per type and grouping) as PNG files in `screenshots/chart-render/`; verify that each file opens and names its fixture

## 2. Chart model and support check

- [ ] 2.1 Add `chart-render/model.ts`: read the plot type, `c:barDir`, `c:grouping`, `c:gapWidth`, `c:overlap`, `c:varyColors`, `c:firstSliceAng`, `c:holeSize`, the series (name, categories or `c:xVal`, values or `c:yVal`, `c:spPr`, `c:dPt`, `c:marker`, `c:smooth`, `c:explosion`), the axes, the title, the legend, and `c:manualLayout`; reuse the cache readers and bounds of `chart-edit/data-model.ts`; verify that `bun run lint` passes and no file passes 1000 lines
- [ ] 2.2 Add `chart-render/support.ts`: refuse a chart with more than one plot, a 3D plot, a secondary axis, shown data labels, a trendline, error bars, drop lines, high-low lines, up-down bars, or a picture fill (design Decision 6); verify in a spec that a `c:bar3DChart` fixture and a bar-plus-line fixture keep `shownAs` `placeholder`
- [ ] 2.3 Apply the bounds of design Decision 7 (points, total points, vertices, label length, format code length, finite numbers, tick count); verify in a spec that a chart past the point bound keeps its placeholder, and that a `NaN` cached value makes a blank point while the other points paint

## 3. Scale, number format, colors, and chart layout

- [ ] 3.1 Add `chart-render/axis-scale.ts` with the Office automatic min, max, and major unit, and the `c:min`, `c:max`, `c:majorUnit`, `c:orientation`, and `c:crosses` overrides; verify in a spec the scenarios "Automatic value axis" (0 to 4.3 gives 0 to 5, unit 1), "Authored bounds win", and "Reversed category axis"
- [ ] 3.2 Add `chart-render/number-format.ts` with the bounded subset (general, decimals, thousands separator, percent, literal text); verify in a spec that `0%` shows 0.25 as `25%`, and that a date code falls back to general
- [ ] 3.3 Add `chart-render/colors.ts`: series and point fills and lines from `c:spPr` through the existing shape fill readers, the default accent sequence with darker and lighter variants after six series, and `c:varyColors` for pie and doughnut points; verify the "Default series colors" and "Explicit point color" scenarios in a spec
- [ ] 3.4 Add `chart-render/chart-text.ts`: title, axis titles, tick labels, and legend entries as `GroupTextboxProjection` stories through `lowerDrawingTextBody`, with theme fonts by default, stable synthesized ids, and the text size estimate of design Decision 4; verify in a spec that a chart title paints in the theme minor font and that a click on it selects the drawing without a caret in the title
- [ ] 3.5 Add `chart-render/chart-layout.ts`: chart area, title band, legend at `c:legendPos`, axis label bands, plot area, and `c:manualLayout`; verify the "Legend at the right", "Deleted legend", and "Auto title of a one-series chart" scenarios in a spec
- [ ] 3.6 Add `chart-render/axes.ts` (axis lines, tick marks, major gridlines, `c:delete`) and `chart-render/markers.ts` (the nine marker symbols); verify in a spec that a deleted axis paints no line and no labels

## 4. Bar, line, and area plots

- [ ] 4.1 Add `chart-render/plot-bar.ts` for column and bar charts with clustered, stacked, and percent stacked grouping, `c:gapWidth`, and `c:overlap`; wire it in `index.ts`; verify the "A column chart paints", "A bar chart lays out horizontally", and "A stacked column chart stacks the series" scenarios in a spec, and compare with the Word captures of task 1.3
- [ ] 4.2 Add `chart-render/plot-line-area.ts` for line charts (markers, smooth lines, blank points by `c:dispBlanksAs`) and area charts, with each grouping; verify the "A percent stacked area chart fills to 100%" scenario and a smooth line fixture in a spec, and compare with the Word captures

## 5. Pie, doughnut, and scatter plots

- [ ] 5.1 Add `chart-render/plot-pie.ts` for pie and doughnut charts (`c:firstSliceAng`, `c:holeSize`, `c:explosion`, at most 64 arc segments for each slice); verify the "Pie slices match the values" and "Doughnut hole" scenarios in a spec, and compare with the Word captures
- [ ] 5.2 Add `chart-render/plot-scatter.ts` for scatter charts on two value axes, with the `c:scatterStyle` and series marker and line choices; verify the "Scatter with markers only" scenario in a spec, and compare with the Word captures

## 6. Built-in renderer and chrome

- [ ] 6.1 Make `renderChart` the initial `chart` entry of the installed renderers in `packages/core/src/store/package/drawing-renderers.ts` (design Decision 3), and keep `installDrawingRenderers({ chart: undefined })` able to remove it; verify in a spec that `chartsRenderable()` is `true` with no install call
- [ ] 6.2 Remove the `TODO(charts)` comment from `packages/core/src/editor/chart-chrome.ts` and update the comment of `drawing-renderers.ts`; verify with `bun run lint`
- [ ] 6.3 Update `packages/angular/src/testing/chart-renderer.ts` and the chart specs (`chart-insert.spec.ts`, `object-control-types.spec.ts`, context menu and menu bar specs) for the built-in renderer; verify with `node local/test-angular-quiet.mjs` on those specs
- [ ] 6.4 Update the toolbar fit and the specs that count toolbar controls for the chart controls that now show (`packages/core/src/editor/toolbar-fit.ts`, `packages/angular/src/lib/toolbar/toolbar.spec.ts`); verify with the toolbar specs
- [ ] 6.5 Confirm that each chart edit (data, type, format) and its undo give a new projection from the edited chart part (design Decision 8), and fix the cache key when it does not; verify the "Data edit repaints" scenario in a spec
- [ ] 6.6 Run `bun run build:packages` and the core API snapshot check; verify that the snapshots do not change, or that only the expected export changes

## 7. Export and integration

- [ ] 7.1 Confirm that `pdf/pdf-paint-drawings.ts` paints the drawn chart geometry and text, and does not ask for the fallback picture of a drawn chart; verify the "PDF export of a chart" scenario with a PDF export of a line chart fixture
- [ ] 7.2 Add a Playwright test `examples/angular/e2e/charts.e2e.ts` that opens `examples/angular/e2e/fixtures/sample.docx`, checks that no chart placeholder shows, inserts a column chart with Insert > Chart, and undoes it; verify with `bun run test:e2e:angular` after an example build
- [ ] 7.3 Update the chart text in `packages/core/README.md` (line 16: charts no longer need a drawing module) and `packages/angular/README.md` ("Add pictures, charts, and shapes": the pages draw the supported chart types, and other charts keep their fallback or placeholder); verify with `bunx prettier --check` on both files
- [ ] 7.4 Run `bun run typecheck`, `bun run lint`, `bun run build:packages`, `bun run test:angular`, and `openspec validate core-chart-renderer --strict`; compare the results with the non-clean baseline of the active change, and verify that no new failure appears
