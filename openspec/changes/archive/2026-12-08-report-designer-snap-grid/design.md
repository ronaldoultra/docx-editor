# Design

## Context

See `proposal.md` for the motivation. The column grid exists today only as snap points. `layout/snap-targets.ts` clamps it (`clampColumnGrid`) and turns it into progressions of snap points (`columnGridsOf`): column starts and column ends with the same step, and row lines from the top margin. Nothing paints it.

The design view of the template designer already paints page furniture. The surface keeps the design view state (`editor/surface-template-design.ts`). The page paint draws the marker labels and band brackets (`output/semantic-paint-template-markers.ts`) as absolute-positioned, `contenteditable=false`, `data-docx-marker`, and `aria-hidden` elements on the sheet. The page paint cache key includes the marker chrome. Print and PDF export convert the tree, not the painted DOM, so furniture never reaches them.

`<docx-report-designer>` forwards its `snap` input to the inner `<docx-editor>`. The `snap` input already reaches moved floating boxes, image drags, and text block drops.

## Goals / Non-Goals

**Goals:**

- The painted grid and the snap points come from one computation, so they cannot drift.
- The engine paints the grid. The Angular adapter only turns it on and off.
- The paint has a fixed cost per page, whatever the grid values are.

**Non-Goals:**

- A public grid input on `<docx-editor>` or a grid member on the `Editor` contract. Only the designer facade shows the grid in this change.
- A grid chrome slot. The toggle is part of the designer header, like the **Design** / **Preview** switch.

## Decisions

### D1. One pure source for the grid lines

A new pure function in `layout/` takes the margin box of a page and a column grid, clamps the grid with the existing bounds, and gives the column progressions (start, step, count) and the row progression (start, step). `columnGridsOf` in `snap-targets.ts` uses it for the snap points, and the painter uses it for the lines. A DOM-free test checks that each painted progression is the same as each snap progression for the same input, including clamped values.

The alternative was to paint from the host values in the adapter. It would duplicate the clamp and the column width math, and a later change to one side would move the lines away from the snap points.

### D2. The output lane paints the grid as page furniture

A new `output/semantic-paint-column-grid.ts` paints one grid layer for each page, behind the page content, in the margin box. The layer is `contenteditable=false`, `data-docx-marker`, `aria-hidden`, and `pointer-events: none`, like the marker chrome. The page paint takes the grid as a paint option, next to `templateMarkers`, and the grid joins the page paint cache key. Showing and hiding the grid is paint-level: it changes no layout, like the paragraph mark toggle.

- Columns paint as one element for each column start and each column end. There are at most 48, because the clamp keeps the count at 24 or fewer.
- Rows paint as one element with a `repeating-linear-gradient` background. The clamp allows a 1 pt row pitch, so one element for each row line could be hundreds of elements on each page. The gradient keeps the cost fixed. The gradient takes only numbers that the engine computed, never a file value.
- The lines use a fixed light color in inline styles, like the marker chrome. The document canvas is not themed.

### D3. The surface keeps the grid, and the designer facade sets it

The surface gets a grid state next to its design view state. A grid change repaints and does not touch the tree or the history. `TemplateDesigner.setDesignGrid(grid | null): boolean` sets it on the current surface and returns `false` with no mounted surface, as `setDesignView` does. A surface that mounts later starts with no grid.

The alternative was a generic `Editor.showColumnGrid`. It would add a public contract member that only the designer uses now. The surface state is generic, so a later change can expose it without rework.

### D4. The designer resolves the grid and the effective `snap`

`report-designer-state.ts` gets `showGrid` and resolves the shown grid: `null` when `snap` is `false` or the view is preview, otherwise `snap.columnGrid` or the default `{ columns: 12, gutterPt: 12, rowPitchPt: 18 }`. The component passes the inner editor an effective `snap`: the host value with `columnGrid` set to the shown grid while the grid shows, and the host value unchanged while it is hidden. An effect calls `setDesignGrid` with the shown grid, in the same place that turns the design view on after a surface mounts.

The **Grid** toggle is a button with `aria-pressed` and the Material `grid_on` icon, next to the switch. `showGrid` is a `model()` input, so the host can bind it two ways. With `snap` set to `false`, the toggle is disabled, and its title gives the reason.

### D5. Strings

`report.grid.toggle` gives the label, and `report.grid.snapOff` gives the reason for the disabled toggle. Both go in `en.json` and `pt-BR.json`.

## Risks / Trade-offs

- [A gradient line can blur at a fractional zoom] → Each line is 1 CSS pixel wide, and the paint scale places the gradient. The columns, which the eye compares most, are elements, not a gradient. The e2e check compares a snapped box edge with the painted line at zoom 100% and 150%.
- [The grid adds visual noise on a dense template] → The color is light, the grid is behind the content, and the toggle hides it in one click.
- [The designer default grid now snaps floating boxes that did not snap to a column before] → The proposal accepts this: what shows is what snaps. Hiding the grid gives the host `snap` back unchanged.
