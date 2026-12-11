# Tasks

## 1. Core grid geometry and paint

- [x] 1.1 Add the pure column grid function in `packages/core/src/layout/` and make `columnGridsOf` in `snap-targets.ts` use it (D1). Verify that the existing snap tests pass unchanged, and add a DOM-free test that the function gives the snap progressions for 12 columns with a row pitch, for no row pitch, and for clamped values (40 columns, a negative gutter).
- [x] 1.2 Add `output/semantic-paint-column-grid.ts`, the grid paint option of the page paint, and the grid in the page paint cache key (D2). Verify with DOM-free paint tests: 12 columns give 24 column elements and one row element in the margin box, the layer has `data-docx-marker`, `aria-hidden`, and `contenteditable=false`, and a change of the grid changes the cache key.
- [x] 1.3 Add the surface grid state and `TemplateDesigner.setDesignGrid` (D3). Verify with tests: show and hide repaint without a tree change or an undo step, `false` with no surface, and a later surface starts with no grid. Check in a test that a select-all copy and a save hold no grid content.
- [x] 1.4 Change the `drawing-snap-alignment` text in `docs/` that says the column grid is never painted, and document `setDesignGrid` with `setDesignView` in `docs/guides/report-templates.mdx`. Verify that the guide builds with the docs check that the repository runs, or with `bunx prettier --check`.

## 2. Angular designer grid

- [x] 2.1 Add `showGrid`, the shown grid, and the effective `snap` to `report-designer-state.ts`, and call `setDesignGrid` where the design view turns on (D4). Verify with `report-designer.component.spec.ts`: the default grid, the `snap.columnGrid` of the host, no grid in preview and back in design view, and no grid with `snap` set to `false`.
- [x] 2.2 Add the **Grid** toggle to the designer header, with `aria-pressed`, the `grid_on` icon, the disabled state and its reason, and the two-way `showGrid` input (D4). Add `report.grid.toggle` and `report.grid.snapOff` to `en.json` and `pt-BR.json` (D5). Verify with a spec that the toggle hides and shows the grid, updates the host binding, and changes no document.
- [x] 2.3 Verify with a spec that, while the grid shows, the inner editor gets the shown grid as `snap.columnGrid`, and a hidden grid gives back the host `snap` unchanged. Check that `report-designer-parity.spec.ts` still passes.
- [x] 2.4 Add a "Show the grid" section to `docs/guides/report-templates.mdx`: the toggle, the default grid, `snap.columnGrid`, and what snaps to the grid. Verify with `bunx prettier --check`.

## 3. Integration checks

- [x] 3.1 Run `bun run typecheck`, `bun run lint`, `bun run build:packages`, `bun run test:core`, and `bun run test:angular`, and compare with the baseline of the active change.
- [x] 3.2 In the example app, add a browser test: the grid shows in design view, the toggle hides it, the preview shows none, and a floating box moved near a column start lines up with a painted line at zoom 100% and 150%. Record the result in `notes/integration-checks.md`.
- [x] 3.3 Run `openspec validate report-designer-snap-grid --strict`.

## Workflow follow-up

- Propose step 3, fields in floating text boxes, after this change. First check that `validateTemplate` and `fillTemplate` read `dx:` controls inside text boxes.
- Archive this change after review.
