# Proposal

## Why

Hosts use text blocks to build form pages from floating text boxes. Today a box lands where the pointer drops it and moves freely, so two boxes on the same line rarely align. You cannot build a clean page from blocks without alignment help.

The editor must show alignment guides and snap a box to fixed points on the page: text lines, other boxes, margins, columns, and invisible grid points. A box from the pane must also keep its place when the text above it changes.

## What Changes

- The engine collects **snap targets** for one page: body text lines, the edges and centers of other floating boxes, the page and margin edges, the page center, and the column edges.
- The engine adds two **invisible grids of snap points**. Neither grid is painted:
  - The Word drawing grid from `settings.xml` (`w:drawingGridHorizontalSpacing`, `w:drawingGridVerticalSpacing`, and the origin settings), read only.
  - A view-only column grid that the host sets: a number of columns, a gutter, and an optional row pitch. It is not saved in the file.
- A new public `Editor` method snaps a box in page points and returns the snapped box and the guides to show.
- A new public query gives the box that `insertTextBox` will make at a client point, so a host can snap it before the insert.
- `insertTextBox` takes an optional exact position. With it, the box anchors to the margin on both axes (`relativeFrom="margin"`) at that position, in one undo step.
- The Angular adapter shows guide lines while you move a floating box and while you drag a text block from the pane. Holding **Alt** turns snapping off for that drag.
- In `'textbox'` mode, a text block drop from the pane snaps and anchors to the margin.
- A new `snap` input on `<docx-editor>` and `<docx-editor-text-blocks>` turns the target kinds on and off and sets the column grid.

## Capabilities

### New Capabilities

- `drawing-snap-alignment`: Snap targets on a page, the drawing grid and the column grid as snap points, the snap result with its guides, and the Alt bypass contract.
- `text-box-placement`: The text box placement query and the exact, margin-anchored placement of `insertTextBox`.
- `angular-drawing-alignment-guides`: The Angular guide overlay during a box move and a text block drop, the `snap` input, and margin-anchored text block drops.

### Modified Capabilities

None. The related drawing and text block specs are still in active changes, so this change adds new capabilities.

## Impact

- `packages/core/src/layout/`: new DOM-free snap target and snap solver modules.
- `packages/core/src/store/package/`: a bounded read of the drawing grid settings in `settings.xml`.
- `packages/core/src/contracts/editor.ts` and `packages/core/src/editor/`: the snap method, the placement query, and the `insertTextBox` position option. These are additive public API changes.
- `packages/core/src/editor/textbox-commands.ts`: the margin-anchored placement.
- `packages/angular/src/lib/images/`: snapping and guides in the move drag, extracted from `image-selection-overlay.component.ts`.
- `packages/angular/src/lib/text-blocks/`: a snapped ghost box during a drag and a margin-anchored drop.
- `examples/angular`: turns on the column grid.
- The public API of `@docx-editor.dev/core` and `@docx-editor.dev/angular` grows. No change is breaking. No new dependency. No new i18n key is expected, because the guides have no text.
