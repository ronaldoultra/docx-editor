# Design

## Context

See `proposal.md` for the motivation. The specs give the behavior. This design gives the current code and the decisions.

- **Move drag.** `packages/angular/src/lib/images/image-selection-overlay.component.ts` (678 lines) runs a drag of an anchored drawing. `onDragMove` changes a preview box in page points. `onDragEnd` calls `finalizeImageOverlayInteraction` and then one `setImagePosition`. `computeMovedImagePosition` (`packages/core/src/editor/image-overlay-geometry.ts`) keeps the reference frames of the file and changes only the offsets that the file has.
- **Pane drop.** `packages/angular/src/lib/text-blocks/text-block-insert.ts` sends `insertTextBox` with `at`. `insertTextbox` (`packages/core/src/editor/textbox-commands.ts`) puts the left edge at the pointer and the top at the top of the line. It clamps the box to the page. The width is `min(300, paragraph width)` and the height is `TEXTBOX_HEIGHT_POINTS`.
- **Layout.** `surface.layout().pages[i]` is a `PageRecord` with `box`, `contentBox`, `columnSeparators`, `fragments` (with line boxes), and `anchoredDrawings`. An `AnchoredDrawingRecord` has its box and its frame origins in page-content coordinates.
- **Settings.** `settingsPartOf(currentPackage())` gives the `settings.xml` root, as `command-protection.ts` reads `w:documentProtection`. Nothing reads the drawing grid today.
- **Tests.** `core` has no unit tests. The Angular specs read `core` from `dist`. So the engine behavior is tested through Angular specs and `bun run test:e2e:angular`.

## Goals / Non-Goals

**Goals:**

- One pure snap solver in `core`, shared by every adapter and every gesture.
- Snapping that is stable: the same input gives the same output, and the preview is the committed result.
- A box from the pane keeps its page position when the text changes.

**Non-Goals:**

- A visible grid. The grids are only snap points.
- Writing or editing the drawing grid settings in `settings.xml`.
- Snapping during a resize, equal-gap guides, and align or distribute commands for several boxes.
- Snapping in a header, a footer, or a table cell, and snapping of inline drawings.
- Chrome slots or a toolbar menu for guides. The `snap` input is the only switch.
- A change to the anchoring of existing boxes. A move keeps the reference frames of the file.

## Decisions

### 1. The solver is DOM-free and lives in `layout/`

Two new modules:

- `packages/core/src/layout/snap-targets.ts`: `snapTargetsOfPage(page, options, grids, excludeDrawingNodeId)` gives x and y target lists in page points. Each target has a position, a span, and a kind.
- `packages/core/src/layout/snap-solve.ts`: `solveSnap(box, targets, thresholdPt, grids)` gives `{ box, guides }`.

Grid points are not in the target list. The solver computes the nearest grid point by arithmetic (`origin + round((edge - origin) / spacing) * spacing`). So a file value never sets a loop count or an array size.

The candidate edges of the moving box are left, center, and right on x, and top, middle, and bottom on y. For each axis, the solver takes the smallest distance within the threshold. On a tie it uses the fixed order `object`, `line`, `page`, `grid`, then the smaller position. The size of the box never changes.

_Alternative:_ a solver in the Angular adapter. Rejected, because a second adapter would have to copy it, and the adapter must not read private layout records.

### 2. Public access is through `query`

New entries in `EditorQueries` and `EditorQueryResults` (`packages/core/src/contracts/editor.ts`):

```ts
snapDrawingBox: {
  pageIndex: number;
  box: { leftPt: number; topPt: number; widthPt: number; heightPt: number };
  excludeDrawingNodeId?: string;
  options: DrawingSnapOptions;
};
textBoxPlacement: { clientX: number; clientY: number };
```

`snapDrawingBox` gives `DrawingSnapResult` (`{ box, guides: readonly DrawingSnapGuide[] }`). `textBoxPlacement` gives `{ pageIndex, leftPt, topPt, widthPt, heightPt } | null`. The box is page-relative, in points.

`DrawingSnapOptions` has `lines`, `objects`, `page`, `drawingGrid`, `columnGrid` (`{ columns, gutterPt, rowPitchPt? } | null`), `thresholdPt`, and `bypass`. The adapter converts `thresholdPx` to points with `overlayCoordinates().paintScale`. The engine clamps `columns` to 1–24, `gutterPt` to 0–72, `rowPitchPt` to 1–720, and `thresholdPt` to 0–72.

_Alternative:_ a new method on `Editor`. Rejected, because `query` already carries typed reads and keeps the `Editor` surface small.

### 3. The drawing grid is a bounded read of `settings.xml`

A new reader in `packages/core/src/store/package/drawing-grid.ts` reads `w:drawingGridHorizontalSpacing`, `w:drawingGridVerticalSpacing`, `w:doNotUseMarginsForDrawingGridOrigin`, `w:drawingGridHorizontalOrigin`, and `w:drawingGridVerticalOrigin`. It accepts only integer twips. It drops a spacing that is not more than zero or that is larger than 31680 twips (22 in, the largest Word page side). It converts twips to points at this boundary. With no spacing, an axis has no grid. The origin is the margin box, unless `w:doNotUseMarginsForDrawingGridOrigin` is on. Then it is the page box plus the explicit origins.

The result is cached by the identity of the settings root. Save does not touch `settings.xml`, so the fidelity oracles do not change.

### 4. Guides tell the adapter what to draw

A `DrawingSnapGuide` is `{ axis: 'x' | 'y'; positionPt; fromPt; toPt; kind }`, in page points.

- An `object` guide spans from the moving box to the target box.
- A `line` guide spans the text line and the box.
- A `page` guide spans the page.
- A `grid` guide spans only the moving box edge, so it shows the point without a visible grid.

### 5. `insertTextBox` takes an exact margin-relative position

`insertTextBox` gets `position?: { leftPt: number; topPt: number }`, valid only with `at`. With it, `insertTextbox` keeps the anchor paragraph and offset from `at`. It builds the drawing with `relativeFrom="margin"` on both axes and the offsets in EMU, clamped so that the box stays on the page. It skips the line-top alignment. It is still one `applyDrawingOps` call, so it is one undo step.

`textBoxPlacement` uses the same `pointTarget` and `pagePositionOf` code as the insert, so the planned box is the box that the insert makes. The adapter snaps that box and sends `leftPt - (contentBox.x - box.x)` as the margin-relative position. The query result gives the margin origin, so the adapter does not need it from elsewhere.

_Alternative:_ `insertTextBox` and then `setImagePosition`. Rejected, because it adds one undo step, and the first step shows a box at the wrong place.

### 6. Angular: one guide overlay and one snap helper

- `packages/angular/src/lib/snap/snap-options.ts`: the public `DocxEditorSnapOptions` type, the `snap` input transform (`boolean | options | null | undefined`), the defaults, and the px-to-pt conversion.
- `packages/angular/src/lib/snap/snap-guides.component.ts`: an internal component that draws a list of guides for one page. It uses `overlayCoordinates()` to place the guides, with `contenteditable=false`, `aria-hidden="true"`, `pointer-events: none`, and the `--doc-snap-guide` token. It creates elements, never HTML from strings.
- The move drag: `onDragMove` builds the preview box, asks `snapDrawingBox` with `excludeDrawingNodeId` of the box, and uses the snapped box. The snapped delta goes into the session, so `onDragEnd` commits the same position. An axis whose `startPosition` has no offset uses the raw delta and drops its guide. `event.altKey` sets `bypass`. To stay under the line cap, the snap step goes into `images/image-drag-snap.ts`.
- The pane drop: in `'textbox'` mode, `cdkDragMoved` (already throttled with `requestAnimationFrame`) asks `textBoxPlacement`, then `snapDrawingBox`, and shows a ghost box and its guides. `cdkDragEnded` uses the last snapped box and sends `insertTextBox` with `at` and `position`. A click insert with no point does not change.
- The `snap` input goes from `<docx-editor>` to the overlay and the pane through `DocxEditorTextBlocksOptions.snap` and a root-level signal. A composed editor sets it on `<docx-editor-text-blocks>` and on the root.

### 7. Default options

Lines, objects, page, and the drawing grid are on. The column grid is off. `thresholdPx` is 6. This keeps the current behavior close for hosts that do not set `snap`, but gives them guides. `examples/angular` turns on a 12-column grid with a 12 pt gutter, to show a page built from blocks.

## Risks / Trade-offs

- [Too many targets on a dense page make the drag slow] → Targets are collected once per drag start and per layout revision, not per pointer move. The solver is linear in the target count.
- [Guides flicker between two close targets] → The fixed tie order and the per-axis nearest rule make the result stable. The adapter changes the guide signal only when the result changes.
- [The placement query and the insert give different boxes] → Both use the same internal functions. An Angular spec checks that the inserted box equals the queried box.
- [Margin anchoring breaks a page that a host wants to reflow] → Only pane drops in `'textbox'` mode use it. A move keeps the frames of the file.
- [Different text box size in Word] → The box size is the current size. Only the reference frame changes, which Word supports.
- [The overlay file is near its line cap] → Decision 6 moves the snap step to a new file.

## Migration Plan

All API changes are additive. No document migration. To roll back, remove the `snap` input and the two queries. Boxes that were already saved keep valid margin-relative positions.
