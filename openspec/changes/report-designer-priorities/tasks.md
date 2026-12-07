# Tasks

## 1. Cheaper live validation

- [x] 1.1 Check that a text edit keeps the other top-level blocks of the body by identity in the next revision, and record the result in `notes/performance.md`. Verify with a new store test in `packages/core/src/store/__tests__/`.
- [x] 1.2 Cache `templateFonts` for each part object (D1), and verify with a test that an edit of the body does not walk the header part again.
- [x] 1.3 Replace the list prototype walk of `unsupportedElementIn` with one walk of each story and a stack of open lists (D1). Verify that `template-validate.test.ts` passes unchanged, plus a new test with three nested lists and a footnote reference in the inner list.
- [x] 1.4 Cache the markers of each top-level block, and give the outline and validation one shared per-revision marker result. Verify with a test that counts block walks for one edit, and with `template-markers.test.ts`.
- [x] 1.5 Add a test that compares live validation with `validateTemplatePackage` over the same revision after a series of edits: type, delete, wrap, and retag. The problems must be equal.
- [x] 1.6 Add a `--budget` flag to `scripts/benchmark-template-validation.mjs` that fails above 50 ms (15 pages) and 100 ms (300 pages). Run it, record the times in `notes/performance.md`, and close the open issue of the earlier change if the budget passes.

## 2. List table wizard

- [x] 2.1 Build the list table nodes in `packages/core/src/editor/template-designer-table.ts` (D2): grid widths, header row with `w:tblHeader`, row band, field controls, optional totals row, and the `TableGrid` style when it exists. Verify with a DOM-free test of the node shape.
- [x] 2.2 Add `insertListTable({ list, columns, totals? })` to the designer facade with the refusals `not-a-list`, `out-of-scope`, `not-collapsed`, and `no-table-here`. Verify with tests for each refusal and for one undo step.
- [x] 2.3 Verify that a list table saves, reopens in the designer with the same outline, and fills with the sample sales data. Add the test to `template-sales-by-date.test.ts` or a new test file.
- [x] 2.4 Add the chrome slot `report.insertListTable` to `report-chrome-controls.ts`, with its command and its disabled reason. Verify with the chrome registry tests.
- [x] 2.5 Add the **Insert list table** dialog to `packages/angular/src/lib/report-designer/`, and verify with a spec for insert, refusal, and keyboard use.
- [x] 2.6 Add the strings to `en.json` and `pt-BR.json`, and add a "Insert a list table" section to `docs/guides/report-templates.mdx`.

## 3. Aggregates and comparisons

- [x] 3.1 Add the kinds `sum`, `count`, `avg`, `min`, and `max` to `template-tag.ts`, and the control level check. Verify with `template-tag.test.ts` and `template-validate.test.ts`.
- [x] 3.2 Add the comparison tail parser in `template-condition.ts` (D3), with no regex and with the literal caps. Verify with tests for every operator, every literal type, and every refusal of the `report-template-comparisons` spec.
- [x] 3.3 Validate aggregates and comparisons against the catalog and the schema: `aggregate-without-list`, `aggregate-type`, and `invalid-comparison`. Verify with `template-validate.test.ts`.
- [x] 3.4 Fill aggregates in `template-fill-aggregate.ts` (D4), with the `limit-exceeded` rejection and the rounding of `groupRows`. Verify with a new `template-fill-aggregates.test.ts` that covers every scenario of the spec.
- [x] 3.5 Fill comparisons in `dx:if` and `dx:unless`, with the `type-mismatch` warning and the strict rejection. Verify with `template-fill-conditions.test.ts`.
- [x] 3.6 Add aggregate insert and comparison retag to the designer facade, and the new design view labels. Verify with designer facade tests.
- [x] 3.7 Add the aggregate entries of the **Fields** pane and the condition and aggregate editors of the marker inspector. Verify with `fields-pane.component.spec.ts` and `marker-inspector.component.spec.ts`.
- [x] 3.8 Change the "Sales by date" example template to use `dx:sum` for the day totals and the grand total, and to take `totals` out of the sample data. Verify that the filled PDF shows the same totals as before, and run `scripts/benchmark-report-template.mjs` to record the fill time.
- [x] 3.9 Add the strings to `en.json` and `pt-BR.json`, and document aggregates and comparisons in `docs/guides/report-templates.mdx`, with the advice on float equality.

## 4. System fields

- [x] 4.1 Add the kind `sys` with the name `now` and the `unknown-system-field` error. Verify with `template-tag.test.ts`.
- [x] 4.2 Add the `issuedAt` fill option, the `@now` schema key, and the `system-field-type` error (D5). Verify with tests for the shared value, the default pattern, a custom pattern, and `invalid-option`.
- [x] 4.3 Verify with a fill test that `PAGE`, `NUMPAGES`, and `SECTIONPAGES` fields survive in a header, a footer, and a list prototype (D6).
- [x] 4.4 Add the system field insert to the designer facade, with the `not-in-header-footer` refusal. Verify with facade tests in the body and in the footer.
- [x] 4.5 Add the **System** group to the **Fields** pane and the `@now` pattern editor to the marker inspector. Verify with the pane and inspector specs.
- [x] 4.6 Add the strings to `en.json` and `pt-BR.json`, put a "Page X of Y" footer and the issue time in the example template header, and document system fields in `docs/guides/report-templates.mdx`.

## 5. Integration checks

- [ ] 5.1 Run `bun run typecheck`, `bun run lint`, `bun run build:packages`, `bun run test:core`, and `bun run test:angular`, and compare with the baseline of the active change.
- [ ] 5.2 In the example app, design a report with a list table, a totals row, a day sum, a negative value condition, the issue time, and "Page X of Y". Save it, open it in Word, and confirm that Word keeps every tag. Record the result in `notes/integration-checks.md`.
- [ ] 5.3 Run `openspec validate report-designer-priorities --strict`.

## Workflow follow-up

- Archive `template-report-generation` before this change.
- Archive this change after review.
