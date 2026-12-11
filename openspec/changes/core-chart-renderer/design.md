# Design

## Context

See `proposal.md` for the motivation and `specs/chart-rendering/spec.md` for the required behavior.

The engine already holds every seam that a chart renderer needs:

- `packages/core/src/store/package/drawing-renderers.ts` declares `DrawingRenderers.chart(anchor, extent, context) => DrawingGraphicProjection | null`. A `guard` wraps each installed renderer, so a throw returns `null`.
- `drawing-content-projection.ts` calls the chart renderer after `projectDiagram` and before `projectCanvas`. On a result, it sets `chartSummary.shownAs` to `chart`. On `null`, the drawing keeps its fallback or placeholder (`mc-fallback-projection.ts`, `layout/drawing-chart-fallback.ts`).
- `ChartRenderContext` gives `resolveChartPart` (the `c:chartSpace` root and the theme major and minor faces) and `resolveSchemeColor`.
- `chart-edit/data-model.ts` reads series, categories, and values from `c:strCache`, `c:numCache`, `c:strLit`, and `c:numLit`, with the bounds `MAX_CHART_POINTS` and `MAX_CHART_SERIES`.
- `drawingml-text-lowering.ts` (`lowerDrawingTextBody`) turns an `a:txBody` into a read-only `w:txbxContent` story. `diagram-projection.ts` uses it to give SmartArt text as `GroupTextboxProjection` entries.
- The page painter and `pdf/pdf-paint-drawings.ts` paint `VectorShapeComponent` lists and group text stories. `drawingProjectionLayoutToken` includes the vector digest, so new geometry moves layout.

Constraints: the `store` lane is DOM-free and has no `TextMeasurer`. Lint caps a file at 1000 lines. The `store` and `layout` lanes refuse varargs array spread (`docx` lint rules), so `Math.max(...values)` is not allowed on file data.

## Goals / Non-Goals

**Goals:**

- Draw the six 2D plot types of the spec with Word-like geometry, colors, and text.
- Refuse cleanly: any chart outside the supported subset returns `null` and keeps today's behavior.
- Keep the renderer pure: the same chart part and extent give the same projection, with no I/O.

**Non-Goals:**

- 3D, combination, secondary axis, radar, stock, bubble, `ofPie`, surface, and chartex charts. Later changes cover them.
- Data labels, trendlines, error bars, drop lines, high-low lines, up-down bars, and minor gridlines. A chart that shows one of them is refused, not drawn without it.
- Chart text editing, chart element selection, and chart hit testing below the drawing level.
- Exact text metrics in the plot area layout (see Decision 4).

## Decisions

### 1. Write the renderer, with no dependency

Chart libraries (Chart.js, ECharts, Recharts) paint to a canvas or a DOM SVG, need a DOM, and have their own look. The renderer must emit EMU polygons in a DOM-free lane, follow the Office axis and color rules, and paint text through the document pipeline. Pure math helpers such as `d3-scale` use a different "nice" rule than Office. The geometry is rectangles, polylines, and flattened arcs, so own code is smaller than an adaptation layer.

The renderer is written from the OOXML specification and from observed Word output. It copies no code from any other chart renderer.

### 2. Place it in the `store` lane, beside `chart-edit/`

New directory `packages/core/src/store/package/chart-render/`. The renderer reads the same tree types and caches as `chart-edit/`, and the contract it implements is in the `store` lane. No new lane edge is needed, so `core-lane-graph.ts` does not change.

Files (each under 1000 lines):

| File | Role |
| --- | --- |
| `index.ts` | `renderChart(anchor, extent, context)`: resolve the part, read the model, refuse or build the projection. |
| `model.ts` | Typed chart model: plot type, grouping, bar direction, gap and overlap, series (name, categories, values, `c:spPr`, `c:dPt`, markers, smooth), axes, title, legend, manual layout. Returns `unsupported` with a reason. |
| `support.ts` | The supported-subset check (one plot, supported type, no refused element). |
| `colors.ts` | Default series and point colors from the theme accents, and `c:spPr` fill and line resolution through the existing shape fill readers. |
| `axis-scale.ts` | Automatic min, max, and major unit (Office rule), authored overrides, orientation, crossing. |
| `number-format.ts` | Bounded format code subset: general, decimals, thousands separator, percent, literal text. |
| `chart-layout.ts` | Chart area and plot area boxes: title, legend, axis label bands, `c:manualLayout`. |
| `plot-bar.ts`, `plot-line-area.ts`, `plot-pie.ts`, `plot-scatter.ts` | Geometry of each plot family as `VectorShapeComponent` lists. |
| `axes.ts` | Axis lines, tick marks, gridlines. |
| `chart-text.ts` | Title, axis titles, tick labels, and legend entries as `GroupTextboxProjection` stories. |
| `markers.ts` | Marker symbols (`circle`, `square`, `diamond`, `triangle`, `x`, `star`, `dash`, `dot`, `plus`). |

### 3. Build in by default, keep it replaceable

The chart renderer is the initial value of the installed renderers in `drawing-renderers.ts`, not an install call in the editor. One default covers every entry point: the editor, the export session, the PDF lane, and headless Node.js use. An install at a composition root would miss one of them, and late installs warn. A host can still replace it with `installDrawingRenderers({ chart })` or remove it with `{ chart: undefined }`.

Alternative considered: opt-in like the `fonts` lane. Rejected, because the chart chrome is already shipped, and a document with charts must not need host code to show them.

### 4. Estimate text size in the plot area layout

The `store` lane has no `TextMeasurer`, but the plot area layout needs the size of the title, the legend, and the tick labels. The renderer estimates a text width from the character count, the font size, and a per-class advance (digits, narrow, wide, average). The text itself paints through the real pipeline, inside a frame that does not wrap, so only the space between elements can differ from Word.

Alternative considered: add an optional `measureText` to `ChartRenderContext`, supplied by the layout lane. It is more exact, but it adds a store-to-layout callback and a cache key for the measurer. It can come later without a change to the spec.

### 5. Chart text as group text stories

Each text element is a synthesized `a:txBody` (from `c:rich` or `c:txPr`, or a default body), lowered with `lowerDrawingTextBody` into a `GroupTextboxProjection`, as `diagram-projection.ts` does for SmartArt. Synthesized ids are derived from the drawing node id and a stable element path, so a repaint keeps them. The text stays read-only, and selection excludes it, as for SmartArt text. Label strings are escaped by the same lowering, which already handles untrusted text.

### 6. Refuse rather than approximate

`support.ts` returns `null` for a chart that has an element the renderer does not draw: a second plot, a secondary axis, `c:dLbls` that show values, a trendline, error bars, a 3D view that changes geometry, or a `c:pictureOptions` fill. A partial chart looks like a correct chart with wrong data, which is worse than the placeholder or the saved fallback picture.

### 7. Bounds

- Series and points: the `chart-edit` bounds (`MAX_CHART_SERIES` 255, `MAX_CHART_POINTS` 4000 per series), plus a total of 20 000 plotted points for one chart.
- Painted vertices: an arc flattens to at most 64 segments for each slice, and a chart past 200 000 vertices is refused.
- Text: labels are cut at `MAX_CHART_LABEL` (255 UTF-16 code units). Format codes longer than 255 units use the general format.
- Numbers: values that are not finite are blank points. Axis bounds that are not finite, or a major unit that gives more than 1000 ticks, make the chart refuse.
- Min and max use loops (`maxOf`, `minOf` in `data-model.ts`), never spread.

### 8. Reuse the projection cache

The renderer adds no cache. Drawing projections are computed per parsed part, and a chart edit writes a new chart part, so the next projection reads the new part. A task confirms this for each chart op (data, type, format) and for undo.

## Risks / Trade-offs

- [The drawn chart differs from Word, and users see it as a bug] → Compare each type with a Word capture before release. Refuse elements that are not drawn. Keep the replaceable default.
- [A document with a correct fallback picture now shows a less exact drawing] → Only classic charts in the supported subset are drawn. Chartex charts, which most often carry a fallback picture, are refused.
- [Estimated text sizes move the plot area] → Use conservative estimates, and keep the measurer hook as a later step (Decision 4).
- [The chart chrome now shows in the Angular toolbar and menus] → Update the toolbar fit and the specs that count controls in the same change. Commit the open `angular-client-brand` toolbar work first.
- [Bundle size grows by about 30 KB to 50 KB in `core`] → Accepted. The code is only geometry and has no dependency.
- [A renderer bug hides a document] → `guard` turns a throw into `null`, so the chart keeps its fallback or placeholder.

## Migration Plan

No data migration. Saved documents do not change, because the renderer only reads. To roll back, remove the default chart renderer from `drawing-renderers.ts`; the chart chrome then hides again through `chartsRenderable()`.

## Open Questions

- The exact advance estimates for chart text (Decision 4) come from a fixture comparison during the work. They change no spec.
