# Proposal

## Why

A chart in an opened document does not show. The engine reads the chart part, its data, and its summary, and it calls an installed chart renderer (`drawingRenderers().chart` in `packages/core/src/store/package/drawing-content-projection.ts`). This project has no chart renderer, so each chart paints its `mc:Fallback` picture or the "Chart not shown" placeholder. Word saves no fallback picture for most classic charts, so most charts show only the placeholder.

The chart chrome is already built: Insert > Chart, Edit chart, the Chart pane, and the chart data and format ops. `chartsRenderable()` hides all of it while no renderer is installed (`TODO(charts)` in `packages/core/src/editor/chart-chrome.ts`). A renderer makes the existing chart features usable.

## What Changes

- Add a chart renderer in `core` with no new dependency. It implements the `DrawingRenderers.chart` contract and returns a `DrawingGraphicProjection`: vector components for the chart geometry, and read-only text stories for the chart text.
- The renderer draws the classic chart (`c:chart`) types of `CHART_INSERT_CHOICES`, with their grouping variants:
  - column and bar (`c:barChart`): clustered, stacked, and percent stacked;
  - line (`c:lineChart`): standard, stacked, and percent stacked, with or without markers;
  - area (`c:areaChart`): standard, stacked, and percent stacked;
  - pie (`c:pieChart`) and doughnut (`c:doughnutChart`);
  - scatter (`c:scatterChart`), with markers, lines, or both.
- The renderer draws the chart title, the legend, the category and value axes with tick labels and number formats, and the major gridlines. Series colors come from `c:spPr` or from the theme accents by the Office rule.
- The renderer refuses (returns `null`) every chart outside this set, for example a 3D, combination, radar, stock, bubble, or chartex chart, or a chart with a secondary axis. The engine then keeps today's behavior: the fallback picture, or the placeholder.
- The editor and the export session install the renderer before the first document opens. `chartsRenderable()` becomes `true`, so Insert > Chart, Edit chart, and the Chart pane show in every adapter with no adapter change.
- Chart edits (data, type, format) paint again at once, because the drawing projection changes with the chart part.

## Capabilities

### New Capabilities

- `chart-rendering`: How the engine draws a chart drawing on the page and in exports: the supported chart types and elements, the colors and scale rules, the text, the refusal of unsupported charts, the bounds on file data, and the installation that turns on the chart chrome.

### Modified Capabilities

None. The `Chart or diagram reserves its extent` scenario of the in-flight `typed-drawings-and-images` change stays true for every chart this renderer refuses.

## Impact

- **Code**: a new directory `packages/core/src/store/package/chart-render/`. Small edits to the renderer installation in `packages/core/src/editor/` and `packages/core/src/export/`, to `packages/core/src/editor/chart-chrome.ts` (remove the `TODO`), and to the Angular chart specs that use `packages/angular/src/testing/chart-renderer.ts`.
- **Behavior**: charts paint on the page and in PDF export. The Angular toolbar, menu bar, and context menu show the chart controls, so toolbar layout and specs that count toolbar controls can change.
- **Public API**: no change to `Editor` or to `ChromeSlotId`. The API snapshots do not change, unless the installation adds one export.
- **Dependencies**: none. The bundle of `core` grows by about 30 KB to 50 KB minified.
- **Security**: chart values come from the file. The renderer bounds series, points, polygon vertices, and number format codes, and it refuses values that are not finite.
- **Tests**: Angular specs for the chart chrome with the real renderer, a Playwright test on `examples/angular/e2e/fixtures/sample.docx`, and visual comparison with Word captures in `screenshots/`.
