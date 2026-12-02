# Tasks

## 1. Repeating section model

- [x] 1.1 Create a Word-authored fixture `packages/core/src/store/__tests__/fixtures/repeating-sections.docx` with a block-level and a row-level `w15:repeatingSection` (one item each, one holding a nested control and a bookmark, the row-level item wrapping three rows); verify it opens in Word without a repair prompt.
- [x] 1.2 Type `w15:repeatingSection` and `w15:repeatingSectionItem` in `store/package/content-control-nodes.ts` at block and row level; verify with a `bun run test:core` test that the summary reports `repeatingSection` with its item count and that both D9 oracles match the fixture.
- [x] 1.3 Add the clone identity allocator beside `store/store/building-block-identities.ts` (fresh `w14:paraId`, `w14:textId`, control `w:id`, dropped bookmarks); verify with a test that a package-wide scan finds no duplicate after 100 clones.
- [x] 1.4 Add the internal op `expandRepeatingSection { controlId, count }` to `tree-op-types.ts`, `tree-op-kinds.ts`, and the collaboration coverage contract; the clone routine copies a list of rows, not one row; verify `bun run build:packages` passes, a test expands a row section to 50 items in one op, and a test expands a three-row item.
- [x] 1.5 Implement `addRepeatingSectionItem` and `removeRepeatingSectionItem` over the same clone routine, replacing the `unsupported` branch in `tree-op-apply.ts`; verify tests for add at end, add at index, remove, index out of range (`invalidArgs`), undo, and a `contentLocked` section (`locked`).
- [x] 1.6 Refuse a clone of an item with a note reference, a comment, or a crossing `w:vMerge` with `unsupported`; verify one test per case that the document does not change.
- [x] 1.7 Update the content controls entry in `openspec/changes/typed-ooxml-paragraph-editor/deferred-features.md` and the `typed-content-controls` note on repeating sections; verify `openspec validate template-report-generation --strict` passes.

## 2. Template lane and marker model

- [x] 2.1 Create `packages/core/src/template/` with a DOM-free `tsconfig.json`, register the lane in `scripts/check-lane-boundaries.mjs` and the lane table (value edge `store`, type edge `contracts`), add the `./template` export to `packages/core/package.json` and the tsup entry, and update `docs/architecture/production-engine-packages.md`; verify `node scripts/check-lane-boundaries.mjs` and `bun run build:packages` pass.
- [x] 2.2 Implement the tag parser (`dx:` kinds, path grammar, `$.` root paths, forbidden segments) with no regex backtracking; verify table-driven tests for valid tags, case sensitivity, 256-character and 8-segment limits, and `__proto__`.
- [x] 2.3 Create the reference fixture `packages/core/src/template/__tests__/fixtures/template-sales-by-date.docx` in Word, modeled on the "Sales by date" report: company, title, period, and `PAGE`/`NUMPAGES` in the page header; one table with a column header row (`w:tblHeader`), a `dx:list:dias` band (date row, `dx:list:vendas` band with a sale row and a nested `dx:list:produtos` row, footer row with count and sums), a grand total row, `dx:unless:dias` for no data, and two lists for payment forms and payment terms; sale rows use `w:trHeight` `exact` to clip long text. Add `sales-by-date.json` with flat sales, product, and payment rows in fictional names. Verify it opens in Word without a repair prompt.
- [x] 2.4 Implement the marker collector over body, header, and footer stories (kind, path, level, nesting, list prototype as one or more rows, 10,000-marker cap); verify tests against `template-sales-by-date.docx`, a band with a nested band, a `w:vMerge` across a band edge, and a header/footer fixture.
- [x] 2.5 Implement the schema reader (`version`, `locale`, `fields`, `products[].price` list paths, the closed date token set) with own-property reads only; verify tests for each type, an unknown type, a bad date pattern, and a `__proto__` key.
- [x] 2.6 Implement the `{{ path }}` keyword scanner (paragraph text across runs, one linear pass, no regex, path grammar from 2.2, `invalid-keyword` across a control, field, or hyperlink boundary) and add keyword markers to the collector; verify tests for split runs, a keyword in a list prototype, `{{ total + tax }}`, and a boundary crossing.
- [x] 2.7 Implement `validateTemplate` (markers, fonts, problems with codes and severities from the spec); verify one test per problem code in `report-template-model`.
- [x] 2.8 Implement `groupRows` and `attachRows` (key-change grouping, first-row fields, `totals` with count and rounded sums, `type-mismatch` for non-numbers, new objects, own properties only, 200,000-row and 3-level caps, forbidden names); verify one test per scenario of "Group flat rows", "Group sums", "Attach detail rows", and "Data helper limits", and a test that turns `sales-by-date.json` into the nested data of the fixture.

## 3. Fill engine

- [x] 3.1 Implement data lookup (current element, `$.` root, own properties, truthiness rules) and the formatters (`text`, `number`, `currency`, `date`, `boolean`) through `Intl`; verify tests for `R$ 1.234,50`, `01/12/2026`, `type-mismatch`, and an inherited `toString`.
- [x] 3.2 Implement `fillTemplate` for fields in every story: run formatting from the first run, `\n` and `\t` mapping, control characters removed, `w:showingPlcHdr` cleared, `missing-value` warnings, and `strict` rejection; verify tests per scenario of the requirements "Field values" and "Missing values".
- [x] 3.3 Implement keyword fill (one text op per keyword, first-character run formatting, one pass, `missing-value`, `keywords: false`); verify one test per scenario of the requirement "Text keyword values".
- [x] 3.4 Implement conditionals (`dx:if`, `dx:unless`) at inline, block, and row level; verify tests for a hidden discount row and the empty list message.
- [x] 3.5 Implement lists through `expandRepeatingSection`, outermost first (clone the band per element, then expand inner lists per copy), with row bands, empty-list removal, and 4-level nesting; verify tests for a product table with header and totals rows, an empty list, categories with products, sales grouped by date in one table, and a sale with no products.
- [x] 3.6 Implement images through `replaceImage` (PNG, JPEG, GIF; signature check; 10 MB cap; template size kept; no URL fetch); verify tests for a per-row photo, a URL string, and a wrong content type.
- [x] 3.7 Implement output cleanup (`markers: 'remove' | 'keep'`), the limits with caller-lowered values, and `AbortSignal` support; verify tests for no `dx:` control in default output, a kept non-marker dropdown, `limit-exceeded` at 10,001 elements, and an abort during a 5,000-element list.
- [x] 3.8 Verify output validity: a test that fills `template-sales-by-date.docx` with the `groupRows` output of `sales-by-date.json`, saves, reopens, and compares `canonicalOoxmlFingerprint` after a second save; a test that two fills are byte-identical; and a manual Word open of the filled fixture.
- [x] 3.9 Check page breaks in the filled fixture: a date row with `w:cantSplit` and `w:keepNext` does not end a page without its first sale row, the column header row repeats on each page, and a clipped `exact` row keeps its height; record any gap as an open issue in the change notes.

## 4. Performance

- [x] 4.1 Add a benchmark script that runs `groupRows` and `attachRows` over 5,000 sales with 3 products each, fills `template-sales-by-date.docx`, and exports it with `exportPdf` in Node.js; record the time per phase in the change notes.
- [x] 4.2 If fill misses the 10-second target, remove the per-op costs that the 4.1 profile shows and rerun 4.1; verify the target is met or record the measured gap as an open issue. (The profile showed a per-op identity scan, the marker cleanup order, and a whole-table merge check, not the control value writes that this task first named.)

## 5. PDF and Web Worker

- [ ] 5.1 Prove that `fillTemplate` and `exportPdf` run in a dedicated Web Worker (HarfBuzz, font faces, no DOM) with a Playwright test in `examples/angular`; verify the worker returns PDF bytes.
- [ ] 5.2 Verify the PDF of the filled sales fixture: same page count as the engine layout, no control chrome, no `dx:` text, and a font warning for a font with no face; add the test beside the existing PDF export tests.

## 6. Angular component

- [x] 6.1 Add the `DocxReportFiller` type, the default filler (imports `@docx-editor.dev/core/template` on first use, runs outside the zone), and `provideDocxReportFiller()` in a new `packages/angular/src/lib/report/` folder; export them from the public API; verify `bun run build:packages` and `adapter-authority.test.ts` pass.
- [x] 6.2 Add the inputs `template`, `reportData`, `reportSchema`, `reportOptions` and the outputs `reportFilled`, `reportFailed` to `docx-editor.component.ts`; `template` wins over `document`; a new reference aborts the running fill; the filled bytes open through the `document` path; keep the file under its `max-lines` cap by putting the logic in `lib/report/`; verify specs for each scenario of "Fill a report from component inputs" and "New data fills the report again".
- [x] 6.3 Show a failed fill in the open-failure state with a new translated message in `packages/core/src/i18n/en.json` and `pt-BR.json`; verify a spec for a strict fill with a missing value.
- [x] 6.4 Verify editing and output: a spec that types in a filled report, undoes once, and saves; a spec that a host without `template` does not load the template engine; a zoneless spec.

## 7. Developer experience and example

- [x] 7.1 Write `docs/guides/report-templates.mdx` (Google developer documentation style): author a template in Word with the Developer tab and the **Tag** property, the `dx:` grammar, `{{ path }}` keywords, row bands for group header, detail, and group footer, mapping from banded report designers (pipeline, group band, subreport, sum), `groupRows` and `attachRows` with the sort rule, the schema, the `<docx-editor>` report inputs, a new fill that drops edits, validation in CI, fonts, and limits; verify each code sample runs against the fixture.
- [x] 7.2 Add a `validate-template` script example that fails a build on any `error` problem; verify it exits non-zero on a broken fixture.
- [x] 7.3 Add the "Sales by date" example to `examples/angular`: template and schema assets from the 2.3 fixture, a mock API that returns flat sales, product, and payment datasets sorted by date, period and company parameters in the example form, data preparation with `groupRows` and `attachRows`, `<docx-editor>` with `template` and `reportData`, a Web Worker filler through `provideDocxReportFiller()`, a button that loads other data, and DOCX and PDF download; verify with `bun run test:e2e:angular` after an example build.

## 8. Integration checks

- [ ] 8.1 Run `bun run typecheck`, `bun run lint`, `bun run build:packages`, `bun run test:core`, `bun run test:angular`, and `openspec validate template-report-generation --strict`; compare against the non-clean baseline of the active change.
