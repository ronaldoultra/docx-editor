# Integration checks

Results of section 3 of `tasks.md`, recorded on 2026-12-08.

## 3.1 Repository checks

Each command ran on branch `angular-adapter` with the work of sections 1 and 2 in place.

| Command | Result |
| --- | --- |
| `bun run typecheck` | Passes for every package that declares the script. |
| `bun run lint` | 0 errors and 10 `no-unused-vars` warnings, all from earlier changes. No warning comes from a file of this change. |
| `bun run build:packages` | Passes. The declaration build prints its known notes about private shared types. None of them comes from this change. |
| `bun run test:core` | 871 pass, 0 fail, across 66 files. |
| `bun run test:angular` | 110 spec files, 1043 pass, 2 skipped, 0 fail. |

The previous change recorded 850 core tests in 63 files and 1033 Angular tests in 109 spec files. The growth is the tests of sections 1 and 2.

The baseline of the active change (`typed-ooxml-paragraph-editor/baseline.md`) records 0 failures. This run adds no failure and no lint error.

`bun run typecheck` and `bun run test:angular` read the `dist` of `core`. Run `bun run build:packages` before them, or they fail on missing declarations and modules.

## 3.2 Design grid in the example app

The browser test `the design grid shows, hides, and aligns a moved box` in `examples/angular/e2e/report-designer-grid.e2e.ts` runs the check in Chromium. It opens the "Vendas por data" sample at `/?designer` in a 1920 × 1080 window.

1. **Design view.** The **Grade** toggle has `aria-pressed="true"`. The first page has one `docx-column-grid` layer with `aria-hidden="true"`, 24 column lines, and one row layer.
2. **The toggle.** A click hides the grid on every page. A second click shows it again.
3. **The preview.** The filled pages have no grid. Design view shows the grid again.
4. **A moved box.** **Novo modelo** opens a blank template, and **Inserir > Caixa de texto** inserts a floating text box. At zoom 100% and then 150%, a move of the box frame puts the left edge of the box 3 px to the right of a column start. During the move, one grid guide (`data-kind="grid"`) shows on a painted column line. After the release, an edge or the center of the box is less than 1 px from a painted column line.

The test passed three runs in a row. It passes with the six tests of `report-designer.e2e.ts` and the two tests of `snap.e2e.ts`. The page threw no error.

### Findings

- The center and the right edge of a box snap to the grid as well as the left edge. At zoom 100% the default text box is 400 px wide. No column start lets the left edge snap alone, because the center or the right edge is then in snap range of another line. So the test accepts the left edge, the center, or the right edge on a painted line.
- The first column start is also the left margin. A box moved there shows a `page` guide, not a `grid` guide. The test does not move the box to that line.
- At zoom 150% the page is wider than the pages area of a 1280 px window. In that window, the toolbar covers the top border of the frame and the zoom control moves into the **Mais** panel. The test uses a 1920 px window.
- The **Caixa de texto** item is disabled when the caret is in a table, and its reason shows in English in the pt-BR interface: "Select a body paragraph outside a table to insert a textbox". This is outside this change.
- In the first run of 3.1, `bun run test:angular` could not resolve `@docx-editor.dev/core/editor`, because another process rebuilt `packages/core/dist` at the same time. A second run passed.

## 3.3 OpenSpec validation

`openspec validate report-designer-snap-grid --strict` reports that the change is valid.
