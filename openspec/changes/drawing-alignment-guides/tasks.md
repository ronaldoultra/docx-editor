# Tasks

## 1. Contracts

- [x] 1.1 Add `DrawingSnapOptions`, `DrawingSnapBox`, `DrawingSnapGuide`, `DrawingSnapResult`, and `TextBoxPlacement` to `packages/core/src/contracts/`, with TSDoc. Add `snapDrawingBox` and `textBoxPlacement` to `EditorQueries` and `EditorQueryResults`. Add `position?: { leftPt; topPt }` to `insertTextBox`. Verify with `bun run build:packages`.
- [x] 1.2 Return typed empty values for the two queries in the facade (`null` placement, unchanged box with no guides) so the build stays green before the implementation. Verify with `bun run build:packages`.

## 2. Drawing grid read

- [x] 2.1 Add `packages/core/src/store/package/drawing-grid.ts`: read the five drawing grid settings from the `settings.xml` root, accept only integer twips, drop spacings that are not in 1–31680, convert to points, and cache by root identity. Verify with `bun run build:packages` and a spec in task 4.4.
- [x] 2.2 Add the new edge, if any, to the lane DAG in `docs/architecture/production-engine-packages.md`. Verify that the file names every import of the new modules.

## 3. Snap targets and solver

- [x] 3.1 Add `packages/core/src/layout/snap-targets.ts`: line tops and bottoms from paragraph fragments, other anchored drawings (axis-aligned bounds, the excluded id left out), page and margin edges, the page center, and column edges from `columnSeparators`. Verify with `bun run build:packages`.
- [x] 3.2 Add `packages/core/src/layout/snap-solve.ts`: per-axis nearest target within the threshold, arithmetic grid points for the drawing grid and the column grid, the tie order `object`, `line`, `page`, `grid`, the bypass flag, and guide spans as in design decision 4. Verify that `bun run lint` passes the varargs-spread rule for `core/src/layout`.
- [x] 3.3 Wire `snapDrawingBox` in the editor facade: clamp the options, read the layout page and the drawing grid, cache the targets per page and layout revision, and call the solver. Verify with `bun run build:packages`.

## 4. Text box placement

- [x] 4.1 Wire `textBoxPlacement` with the same `pointTarget` and `pagePositionOf` code as `insertTextbox`. Return `null` where the insert refuses, and do not change the selection. Verify with `bun run build:packages`.
- [x] 4.2 Support `position` in `insertTextbox` (`packages/core/src/editor/textbox-commands.ts`): refuse it without `at` or with a value that is not finite (`invalidArgs`), build the drawing with `relativeFrom="margin"` on both axes, clamp to the page, and keep one `applyDrawingOps` call. Verify with `bun run build:packages`.
- [x] 4.3 Document the two queries and the `position` option in `packages/core/README.md`. Verify that each code sample has a sentence before it.
- [x] 4.4 Add Angular specs in `packages/angular/src/lib/snap/` against the `core` `dist` for the scenarios of `drawing-snap-alignment` and `text-box-placement`: margin snap, no-target result, per-axis snap, same-line boxes, excluded id, drawing grid from a test `settings.xml`, hostile grid values, column grid, tie order, bypass, the placement query, exact margin position, one undo step, refusals, and save/reopen. Verify with `node local/test-angular-quiet.mjs src/lib/snap`.

## 5. Angular snap options and guide overlay

- [x] 5.1 Add `packages/angular/src/lib/snap/snap-options.ts`: `DocxEditorSnapOptions`, the `snap` input transform, the defaults (lines, objects, page, drawing grid on, column grid off, `thresholdPx` 6), and px-to-pt conversion with `paintScale`. Export the public type. Verify with spec tests for the transform.
- [x] 5.2 Add the `--doc-snap-guide` token to the core stylesheet for light and dark mode, and add `snap-guides.component.ts`: guides for one page, placed with `overlayCoordinates()`, `contenteditable=false`, `aria-hidden`, no pointer events, built with `createElement`. Verify with a spec that renders guides and checks the attributes.
- [x] 5.3 Add the `snap` input to `<docx-editor>` and to `DocxEditorTextBlocksOptions`, and pass it to the overlay and the pane through a root-level signal. Verify with a spec that `[snap]="false"` gives no guides.

## 6. Snap during a move

- [x] 6.1 Add `packages/angular/src/lib/images/image-drag-snap.ts` and call it from `onDragMove` in `image-selection-overlay.component.ts`: snap the preview, keep the raw delta on an axis with no offset, set `bypass` from `event.altKey`, and keep the snapped delta for `onDragEnd`. Verify that the file stays under its line cap with `bun run lint`.
- [x] 6.2 Show the guides during the drag and clear them on release and cancel. Verify with specs for the same-line move, the Alt bypass, guide clean-up, and the axis without an offset.

## 7. Snap during a pane drop

- [ ] 7.1 In `'textbox'` mode, in the throttled `cdkDragMoved`, query `textBoxPlacement`, snap it, and show a ghost box with its guides. Show nothing for a `null` placement or in `'text'` mode. Verify with specs for each case.
- [ ] 7.2 On `cdkDragEnded`, send `insertTextBox` with `at` and the snapped margin-relative `position`. Keep the click insert unchanged. Verify with a spec that the new box anchors to the margin at the snapped place.
- [ ] 7.3 Document the `snap` input, the Alt bypass, and margin-anchored drops in `packages/angular/README.md` near "Add text blocks". Verify that each code sample has a sentence before it.

## 8. Example and integration checks

- [ ] 8.1 Turn on a 12-column grid with a 12 pt gutter in `examples/angular`. Verify with `bun run build:packages` and an example build.
- [ ] 8.2 Add an e2e test in `examples/angular/e2e/`: drop two blocks, move the second near the top of the first, and check that the tops are equal after release. Verify with `bun run test:e2e:angular`.
- [ ] 8.3 Update the API snapshots of `@docx-editor.dev/core` and `@docx-editor.dev/angular`. Verify that the extractor passes without `--local`.
- [ ] 8.4 Run `bun run typecheck`, `bun run lint`, `bun run build:packages`, `bun run test:angular`, and `openspec validate drawing-alignment-guides --strict`. Compare the results with the baseline of the active change.
- [ ] 8.5 Open a saved file with a snapped, margin-anchored box in Word. Verify that the box is at the same place and that `settings.xml` did not change.

## Workflow follow-up

- Archive the change after review.
