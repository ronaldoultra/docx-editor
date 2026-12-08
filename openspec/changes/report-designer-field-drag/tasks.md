# Tasks

## 1. Core drop check and insert at a position

- [x] 1.1 Move the site check of `landListTable` into a pure `listTableSiteRefusal`, and `insideInlineControl` into a shared helper (D1). Verify that the list table tests pass unchanged.
- [x] 1.2 Add `templateDropCheck(entry, at)` in a new `packages/core/src/editor/template-designer-drop.ts`, and expose it on the designer facade (D1). Verify with DOM-free tests for a valid field, `out-of-scope`, `locked` inside a field, `notFound` for an unknown paragraph, `not-a-list`, and `no-table-here`. Each test also checks that the selection and the package revision do not change.
- [x] 1.3 Add the optional `at` position to `insertTemplateMarker` (D1). Verify with tests: an insert in a table cell of the `dx:list:vendas` band gives the same control as a click insert, one undo removes it, and a refused insert keeps the document and the previous selection.
- [x] 1.4 Add a test that the drop check and the insert give the same result at the same positions, over each paragraph of `template-sales-by-date.docx` and three catalog entries.

## 2. Angular drag from the Fields pane

- [x] 2.1 Extract the internal drop feedback part from `text-block-drop-overlay.component.ts`, and keep the public text-block overlay as a wrapper with the same inputs (D3). Verify that `text-block-drop-overlay.spec.ts` and `text-blocks.spec.ts` pass unchanged.
- [x] 2.2 Make the available value entries and list entries of the **Fields** pane drag with CDK, disabled for unavailable entries, preview, and a read-only designer (D2). Verify with `fields-pane.component.spec.ts`: the drag is disabled where the spec says, and a row click still inserts.
- [x] 2.3 Check the target on each drag move with `positionAtPoint` and `templateDropCheck`, and show the drop feedback for an invalid target. Verify with a spec that an `out-of-scope` target shows its translated reason and that the caret does not move.
- [x] 2.4 Insert a dropped field at the drop point and focus the document. Show the reason in the pane status for an invalid drop or a drop outside the page. Verify with specs for a drop in a cell, a refused drop, and a drop with no position.
- [x] 2.5 Add `listTableInitialList` to `report-designer-state.ts`, and make a list drop move the caret and open the **Insert list table** dialog with that list chosen. Verify with `list-table-dialog.component.spec.ts`.
- [x] 2.6 Confirm the autoscroll path of the text blocks pane and use it for the **Fields** pane (D4). Verify in the example app that a drag to the bottom edge scrolls the pages.
- [x] 2.7 Add the drop strings to `en.json` and `pt-BR.json`, and add a "Drag a field onto the page" section to `docs/guides/report-templates.mdx`.

## 3. Integration checks

- [x] 3.1 Run `bun run typecheck`, `bun run lint`, `bun run build:packages`, `bun run test:core`, and `bun run test:angular`, and compare with the baseline of the active change.
- [x] 3.2 In the example app, drag a header field, a field into a list band cell, and a list onto an empty paragraph. Save the template, fill it with the sample data, and confirm the result. Record it in `notes/integration-checks.md`.
- [ ] 3.3 Run `openspec validate report-designer-field-drag --strict`.

## Workflow follow-up

- Propose step 2, the snap grid in design view, after this change.
- Before step 3, check that `validateTemplate` and `fillTemplate` read `dx:` controls inside text boxes.
- Archive this change after review.
