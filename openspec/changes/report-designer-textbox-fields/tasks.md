# Tasks

## 1. Template model and fill

- [x] 1.1 Make the marker walk read only the live branch of `mc:AlternateContent` (D1). Verify with DOM-free tests in `packages/core/src/template/__tests__/`: a DrawingML text box gives one marker, a Word text box with `mc:Choice` and `mc:Fallback` copies gives one marker, a box in a header gives the header part name, and a box in a paragraph list prototype resolves against the item and matches `items[].sku` in a schema.
- [x] 1.2 Check that fill of a Word text box fills the live copy and that the saved file has the filled value in both copies. Verify with a fill test that reads both `w:txbxContent` elements of the output.
- [x] 1.3 Renumber the `wp:docPr` ids of drawings in the second and later list copies (D2). Verify with fill tests: a text box in a row band and a `dx:image` picture in a row band give unique ids, two fills give the same bytes, and the output reopens with a stable `canonicalOoxmlFingerprint`.
- [x] 1.4 Add a "Fields in text boxes" note to `docs/guides/report-templates.mdx`: a field can go in a text box, its list scope, and the body, header, and footer stories. Verify with `bunx prettier --check`.

## 2. Designer facade

- [x] 2.1 Use the anchor paragraph of a text box for the list scope, the lock checks, and the drop check when the caret or the position is in a text box, and sort an outline entry at its anchor (D3). Verify with tests in `packages/core/src/editor/__tests__/`: a field insert in a body text box, the `dx:field:sku` tag in a box in a list prototype, a drop check in a box, and an outline entry that selects the control in the box.
- [x] 2.2 Add `insertTemplateFieldBox(path, at)` to the template designer facade, with its result codes (D4). Verify with tests: the box is at the margin position, holds the field, writes `a:spAutoFit`, and one undo removes it; a table cell, a header, and suggesting mode refuse with the text box codes; `items[].sku` outside a list refuses with `out-of-scope`; a refusal changes neither the document nor the selection.
- [x] 2.3 Document `insertTemplateFieldBox` in `docs/guides/report-templates.mdx` with the other designer commands. Verify with `bunx prettier --check`.

## 3. Angular designer

- [x] 3.1 Move the text block drop plan to a shared module that the text blocks pane and the Fields pane import, with no change of behavior (D5). Verify that the text blocks specs and `text-block-drop-snap` specs pass unchanged.
- [x] 3.2 Add the drop mode radio group to the Fields pane and the two-way `fieldDropMode` input, `'text'` by default, and add the keys of D6 to `en.json` and `pt-BR.json`. Verify with a spec: the default, the host binding after a change in the pane, no document change, and a list entry that does not drag in `'textbox'` mode, with its reason. Add `fieldDropMode` to the parity list of `report-designer-parity.spec.ts` if the parity check needs it.
- [x] 3.3 In `'textbox'` mode, show the snapped planned box and the guides while a value entry drags, show the invalid outline and reason where the command refuses, and insert the field box at the snapped place on drop (D5). Verify with specs: a valid drop inserts one box with the field in one undo step, the box lines up with the design grid, a drop on a table changes nothing and shows the reason, and the bypass key inserts the unsnapped box.
- [x] 3.4 Add a "Put a field in a text box" section to `docs/guides/report-templates.mdx`: the drop mode, the snap to the grid, and the refusals. Verify with `bunx prettier --check`.

## 4. Integration checks

- [ ] 4.1 Run `bun run typecheck`, `bun run lint`, `bun run build:packages`, `bun run test:core`, and `bun run test:angular`, and compare with the baseline of the active change. Record the result in `notes/integration-checks.md`.
- [ ] 4.2 In the example app, add a browser test: in **Text box** mode, drag `company` onto the page near a column line, check that the new box lines up with a painted line and holds the field, open the preview and check that the box shows the company name in full, and check that the saved template has unique `wp:docPr` ids. Record the result in `notes/integration-checks.md`.
- [ ] 4.3 Run `openspec validate report-designer-textbox-fields --strict`.

## Workflow follow-up

- Archive this change after review.
