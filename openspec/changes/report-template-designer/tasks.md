# Tasks

## 1. Wrap authoring ops

- [x] 1.1 Add `wrapBlocksInContentControl` to `tree-op-types.ts`, `tree-op-kinds.ts`, the validator, and the revision counter, with the apply in a new `store/store/tree-op-content-control-wrap.ts`; verify `bun run test:core` tests for two paragraphs, a paragraph and a table, `not-adjacent-siblings`, `locked`, and undo with a matching `canonicalOoxmlFingerprint`.
- [x] 1.2 Add `wrapRowsInContentControl` over consecutive rows of one table or of one row-level control, with the nested and partial overlap rules and the vertical merge check shared with the repeating section clone; verify tests for a three-row band, a nested band, a partial overlap (`invalidArgs`), and a merge across the edge (`unsupported`).
- [x] 1.3 Accept `picture` in `insertContentControl` when the range holds exactly one inline drawing; widen `InsertableContentControlType` in `contracts/types.ts` and update its comment; verify tests for a wrapped logo and a range with text (`invalidArgs`).
- [x] 1.4 Add the `wrapBlocksInContentControl` and `wrapRowsInContentControl` edits to `DocEdits` in `contracts/document.ts`, map them in the edit dispatch, and add the three ops to the collaboration op coverage contract; verify `bun run build:packages` and the coverage test pass.
- [x] 1.5 Verify round trip: a test that wraps a band, saves, reopens, and finds a row-level control with the same tag, title, and rows; a test that every `w:id` stays unique; a manual Word open of the saved file with no repair prompt.

## 2. Template lane: catalog, scope, and inference

- [x] 2.1 Implement `fieldCatalog(schema?, sample?)` in `template/template-catalog.ts` (schema keys with `[]`, type, list scope, source, `type-mismatch` notes, own properties only, forbidden keys skipped, limits of 100 elements, 8 levels, and 2,000 paths with `limit-exceeded`); verify one test per scenario of "Field catalog from a schema and sample data", "Schema type wins over the sample type", and "Untrusted sample data".
- [x] 2.2 Implement `fieldsInScope(catalog, scope)` (relative paths, `$.` root paths, outer list paths hidden); verify tests for the root scope and the `dias[].vendas[]` scope of `sales-by-date.json`.
- [x] 2.3 Implement `inferSchema(sample)` in `template/template-infer-schema.ts`; verify one test per scenario of "Infer a schema from sample data", and a test that `readTemplateSchema` accepts the output for `sales-by-date.json`.
- [x] 2.4 Export the new functions and types from `template/index.ts`; verify `bun run build:packages` passes and `node scripts/check-lane-boundaries.mjs` passes.

## 3. Editor designer facade

- [x] 3.1 Add the lazy `editor` → `template` edge to `core-lane-graph.ts`, `scripts/check-lane-boundaries.mjs`, and `docs/architecture/production-engine-packages.md`; create `editor/template-designer.ts` with `createTemplateDesigner(editor)` and `scopeAt(selection)`; verify the lane tests pass and a test that the scope of a caret in a `produtos` row is `dias[].vendas[].produtos[]`.
- [x] 3.2 Implement `templateMarkers()` (document order over body, header, and footer, kind, path, level, story, scope, parent, selectable position, refresh after each change); verify a test against `template-sales-by-date.docx` for the nested `dias`, `vendas`, `produtos` outline and the header fields.
- [x] 3.3 Implement `insertTemplateMarker` for fields (empty control at a caret, wrap of a selection in one paragraph, relative or `$.` path, translated title) and for keywords (`{{ path }}` text); verify one test per scenario of "Insert a field marker" and "Insert a keyword marker", including `out-of-scope`.
- [x] 3.4 Implement `wrapTemplateMarker` for `list`, `if`, `unless`, and `image` over the selection (blocks, rows of one table, inline text, one picture) with the `invalid-level` and `not-a-list` refusals; verify one test per scenario of "Wrap the selection as a list or a condition" and "Wrap a picture as an image marker".
- [x] 3.5 Implement `retagTemplateMarker` and `removeTemplateMarker` (one undo step, tag and title together, keyword text removal, native repeating sections kept); verify one test per scenario of "Change and remove a marker" and a test that a Word repeating section keeps its form after a rename and a save.
- [x] 3.5b List each `dx:` control whose tag cannot be read (`invalid-tag`, `invalid-path`) as an `invalid` outline entry in document order: `invalidControls` in `collectTemplateMarkers`, the merge in `templateOutline` with outline indices for `parent` and `parentList`, and `retagTemplateMarker` and `removeTemplateMarker` over it (the kind of the tag kept, `invalid-level` when there is none); verify tests for "Fix a broken path", "Unknown kind", the outline order, and a removal that keeps the content.
- [x] 3.6 Implement `validateOpenTemplate(schema?)` with the 500 ms debounce, stale result drop, and position mapping through node ids; verify tests for `invalid-path` with a position, the problem gone after a fix, and a dropped stale result.
- [x] 3.7 Measure validation on a 300-page template built by filling the sales fixture with `markers: 'keep'`; record the time in `notes/performance.md`; if it is over 50 ms, record an open issue for the worker path of design D5.
- [x] 3.8 Verify the facade end to end: a test that designs the "Field", "row band list", and "condition" template from a blank document through the facade only, saves it, and fills it with `fillTemplate` with no `error` problem.

## 4. Design view chrome

- [x] 4.1 Add the `templateDesign` surface option and paint a kind and path label on each `dx:` control as `contenteditable=false` furniture with `data-docx-marker`, colored with new `--doc-*` tokens in the core stylesheet; verify a browser test that the label shows and cannot be selected.
- [x] 4.2 Paint the nested band brackets in the page margin for row-level `dx:` controls, split per page when a band breaks across pages; verify a browser test for three nested brackets on the sales template.
- [x] 4.3 Verify that labels and brackets are not saved, not in the PDF export, and not painted when `templateDesign` is off; add a test for each.

## 5. Report chrome slots and i18n

- [x] 5.1 Add the `report` group to `CHROME_GROUPS` with `report.insertField`, `report.wrapList`, `report.wrapCondition`, `report.wrapImage`, and `report.preview`, wired through `commandForSlot` and `toolbarCommandState` with disabled reasons; verify tests for a disabled `report.wrapList` on a text selection and all slots disabled outside a designer.
- [x] 5.2 Add the designer strings (pane titles, kind labels, control titles, problem messages for each `TemplateProblemCode`, refusal reasons, preview states) to `packages/core/src/i18n/en.json` and `pt-BR.json`; verify both files hold the same keys with a short script run.

## 6. Angular component

- [x] 6.1 Create `packages/angular/src/lib/report-designer/` with `report-designer.component.ts` and `report-designer-state.ts`: inputs `template`, `schema`, `sampleData`, `save()`, output `templateChange`, a `docxEditorRoot` with the existing toolbar and viewport, and `templateDesign` on; export it from the public API; verify `bun run build:packages`, `adapter-authority.test.ts`, and specs for each scenario of "Designer inputs" and "Save the template and the schema".
- [x] 6.2 Add `fields-pane.component.ts` (catalog tree, scope at the caret, unavailable entries with the reason, insert on activate, keyboard navigation); verify specs for each scenario of "Fields pane".
- [x] 6.3 Add `structure-pane.component.ts` (marker outline tree, select, rename, remove); verify specs for each scenario of "Structure pane".
- [x] 6.4 Add `marker-inspector.component.ts` (path, kind, and schema format editing; schema errors shown, schema kept); verify specs for each scenario of "Marker inspector".
- [x] 6.5 Add `problems-pane.component.ts` (translated messages, severity, error count, move to position); verify specs for each scenario of "Problems pane".
- [x] 6.6 Implement the **Design** / **Preview** switch over `DocxReportFiller`: detach the design editor, open the filled bytes in a `view` editor, show fill warnings as preview problems, cancel through the `AbortSignal`, attach the design editor again on return; verify specs for "Preview and return", "Warning link", "No sample data", and a refused fill.
- [x] 6.7 Verify adapter rules: a zoneless spec that inserts a field and sees it in the **Structure** pane, and a spec that a host without the designer does not load `@docx-editor.dev/core/template`.

## 7. Example and docs

- [x] 7.1 Add a "Report designer" page to `examples/angular` that opens `template-sales-by-date.docx` with `sales-by-date.json` (prepared with `groupRows` and `attachRows`) and `sales-by-date.schema.json`, a "New template" button, preview in the existing report worker, and download of the template and the schema; verify with `bun run test:e2e:angular` after an example build.
- [x] 7.2 Add a "Design a report template" section to `docs/guides/report-templates.mdx` (open the designer, insert fields, wrap row bands, set formats, read problems, preview, save); verify each code sample against the example.

## 8. Integration checks

- [ ] 8.1 Run `bun run typecheck`, `bun run lint`, `bun run build:packages`, `bun run test:core`, `bun run test:angular`, and `openspec validate report-template-designer --strict`; compare against the non-clean baseline of the active change.
