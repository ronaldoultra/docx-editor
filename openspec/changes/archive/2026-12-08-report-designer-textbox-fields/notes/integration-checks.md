# Integration checks

Results of section 4 of `tasks.md`, recorded on 2026-12-08.

## 4.1 Repository checks

Each command ran on branch `angular-adapter` with the work of sections 1 to 3 in place.

| Command | Result |
| --- | --- |
| `bun run build:packages` | Passes. The declaration build prints its known notes about private shared types. None of them comes from this change. |
| `bun run typecheck` | Passes for every package that declares the script. |
| `bun run lint` | 0 errors and 10 `no-unused-vars` warnings, all from earlier changes. No warning comes from a file of this change. |
| `bun run test:core` | 896 pass, 0 fail, across 68 files. |
| `bun run test:angular` | 112 spec files, 1059 pass, 2 skipped, 0 fail. |

The previous change (`report-designer-snap-grid`) recorded 871 core tests in 66 files and 1043 Angular tests in 110 spec files. The growth is the tests of sections 1 to 3.

The baseline of the active change (`typed-ooxml-paragraph-editor/baseline.md`) records 0 failures. This run adds no failure and no lint error.

## 4.2 Field box in the example app

The browser test `drops a field in a new text box on the design grid` in `examples/angular/e2e/report-designer-field-box.e2e.ts` runs the check in Chromium. It opens `/?designer` in a 1920 × 1080 window, then **Novo modelo** opens a blank template. The sample data stays, so the Fields pane lists `company`.

1. **Grid and mode.** **Formatar > Grade** shows the column grid. The **Caixa de texto** radio of the Fields pane gets `aria-checked="true"`.
2. **The drag.** The test holds `company` 3 px to the right of a column start in the body. The planned box (`data-docx-snap-ghost`) shows, and a grid guide (`data-kind="grid"`) shows on a painted column line. An edge or the center of the planned box is less than 1 px from a painted line.
3. **The drop.** The release inserts one `docx-drawing-textbox`. An edge or the center of the box is less than 1 px from a painted column line.
4. **A second box.** A drag of `title` lower on the page inserts a second box, so the saved template has two drawings.
5. **The saved template.** Each `w:txbxContent` of `word/document.xml` holds one field control, and the two boxes hold `dx:field:company` and `dx:field:title`. The two `wp:docPr` ids are different. The status shows 0 errors.
6. **The preview.** The filled pages show two text boxes. The box with `Comercial Exemplo Ltda.` holds the full name: the text range of the box is inside the box frame, within 1 px.

The test passed three runs in a row. It passes with the six tests of `report-designer.e2e.ts`, the test of `report-designer-grid.e2e.ts`, and the two tests of `snap.e2e.ts`. The page threw no error.

### Findings

- After a field box drop, the caret is in the new box. A second drag in **Caixa de texto** mode then finds no position outside the box, and the pane shows "Solte o campo na página." while the pointer is on the page. **Escape** moves the caret out of the box, and the next drag works. The test presses **Escape** before the second drag. The message does not tell the user what to do. A follow-up can plan the drag against the body story, or give a clearer reason.
- The new box for `company` is about 397 px wide at zoom 100%, and the filled name fits on one line. So this run does not show whether the engine layout grows a box for a value longer than the box (the risk "A long value does not fit the box" of `design.md`).

## 4.3 OpenSpec validation

`openspec validate report-designer-textbox-fields --strict` reports that the change is valid.
