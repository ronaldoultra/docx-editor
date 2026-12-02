# Design

## Context

See `proposal.md` for the motivation. The pieces that this design builds on exist today:

- Typed content controls at block, inline, row, and cell level (`store/package/content-control-nodes.ts`, `ContentControlLevel`), with lock enforcement in the op validator and `setContentControlValue`.
- A headless write path: `readOoxmlPackage` → `TreePackageStore` (`transact` over every story) → `currentPackage()` → `writeOoxmlPackage`. No DOM and no ProseMirror.
- `TreePackageStore.replaceImage` for picture resources.
- `exportPdf(source: Uint8Array | HeadlessDocumentView, options)` in the lazy `pdf` lane, which runs in browsers and Node.js.
- Table layout with `w:tblHeader` repeats and row pagination.

Constraints from `AGENTS.md`: the tree store is the only write path; `store` and new runtime-neutral lanes are DOM-free; every file value is attacker-controlled; `max-lines` caps apply; the lane DAG lives in `packages/core/src/__tests__/core-lane-graph.ts`.

The first users are developers who ship ready-made templates. They come from banded report designers (FastReport, ReportBuilder): a flat dataset per pipeline, group bands by key, a detail band, subreports for detail datasets, and sums in group footers. The reference report is "Sales by date": groups by date, one row per sale, a product subreport per sale, a footer with a count and sums per date, a grand total, and two summary lists by payment form and payment terms. The host selects and loads the data through its own API. The data is already calculated when it reaches `<docx-editor>`. The outputs are a preview in the editor, a DOCX file, and a PDF file.

The Angular component already has `save()` for DOCX bytes and a PDF export dialog. The `keywords` feature (`packages/angular/src/lib/keywords/`) replaces `{{ key }}` text in a live editor only.

## Goals / Non-Goals

**Goals:**

- One call fills a template; one more call makes the PDF. Both run in a Web Worker.
- A template author needs only Word: the Developer tab, content controls, and the **Tag** property. Simple values can be typed as `{{ path }}` text.
- A host passes `template` and `reportData` to `<docx-editor>` and gets an editable filled report.
- A 5,000-row product report fills and exports in under 10 seconds in a worker on a mid-range laptop. This is a measured target, not a spec.
- Problems in a template show up at build time through `validateTemplate`, not in production.

**Non-Goals:**

- No expression language, no aggregates, no number arithmetic.
- No authoring UI in the editor and no Angular template panel in this change. The component gets fill inputs, not an authoring tool.
- The component does not fetch data and does not confirm before a new fill replaces an edited report.
- No data binding through `w:dataBinding` and customXml parts. Fill writes content, not a data store.
- No `{{ key }}` keyword import, and no change to `angular-document-keywords`.

## Decisions

### D1. Markers are content controls with a `dx:` tag

Content controls are native to Word, already typed in the engine, survive Word round trips, and give each marker a structural boundary. A row-level control wraps one or more consecutive table rows (D11).

Alternatives:

- `{{ key }}` text delimiters, extended with `{{#list}}` blocks. Rejected: Word splits text across runs, the delimiters have no structural boundary for a table row, and a loop that spans paragraphs needs a parser over text, not a tree.
- `MERGEFIELD` fields. Rejected: no repeat and no condition in Word's own model.
- `w:dataBinding` to a customXml part. Rejected for fill: a bound control mirrors one node, so a list still needs repeating sections, and the cached text still needs a rewrite before PDF.

Text keywords are accepted as a second form for scalar values only (D9). The tag keywords are English (`field`, `list`, `if`, `unless`, `image`) because tags are part of the public template contract.

### D2. Two list forms, one prototype rule

`dx:list` accepts both a `w15:repeatingSection` (what Word's **Repeating Section Content Control** button makes) and a plain rich text control that wraps the prototype. Developers find the plain form easier to author; the native form keeps Word's own add-item button working in `markers: 'keep'` output. For a native section, the first item is the prototype and extra items produce `extra-list-items`.

### D3. A new `template` lane over `store`

`packages/core/src/template/` is runtime-neutral and DOM-free. Its value edge is `store`; it may name `contracts` types. It does not import `layout`, `output`, `binding`, `editor`, or `pdf`. The host calls `exportPdf` itself, so the `pdf` lane stays lazy and the template lane stays small. A combined `generateReportPdf` helper is not part of the core API; the Angular example shows the two calls in a worker.

Alternative: put fill in the `pdf` lane. Rejected: it would tie DOCX output to pdfkit and give `pdf` a new edge.

### D4. Fill is a sequence of tree ops in one transaction per story

Fill opens a fresh `TreePackageStore` for each call, discards its undo history at the end, and works bottom-up:

1. Collect markers in every story (body, headers, footers) with their levels and nesting.
2. Conditionals: remove a falsy `dx:if` or truthy `dx:unless` with `deleteBlock`, a row delete, or an inline content delete.
3. Lists, outermost first: expand with a new internal op `expandRepeatingSection { controlId, count }`. It clones the prototype `count` times in one op, with one identity allocator pass. Each copy then expands its inner lists against its own element, because the inner count differs per element. `addRepeatingSectionItem` uses the same clone routine with `count = 1`.
4. Fields: `setContentControlValue` with the formatted string. Line breaks and tabs map to `w:br` and `w:tab`, as the value planner already writes runs.
5. Images: `replaceImage` with validated bytes.
6. Cleanup: `removeContentControl` (keep content) on every `dx:` control when `markers` is `'remove'`.

Each story is one `transact`. The result is `writeOoxmlPackage(store.currentPackage())`.

Alternative: build the filled tree directly and write it with one `replaceStoryBlocks`. Rejected: it bypasses per-op validation and lock checks, which the "one write path" rule exists for.

### D5. Clone identity allocation

One allocator walks the package once and records every `w14:paraId`, `w14:textId`, content control `w:id`, and bookmark `w:id` in use. Each clone draws fresh values from it. Bookmarks in a clone are dropped, not renamed, because Word requires unique names and a report has no use for copies. The allocator lives in `store/store/` next to `building-block-identities.ts`, which solves the same problem for building blocks, and reuses its minting.

### D6. Formatting through `Intl` with a fixed pattern grammar

`number` and `currency` use `Intl.NumberFormat`. `date` reads ISO 8601 strings only and writes a pattern from a closed token set (`d dd M MM MMM MMMM yy yyyy H HH mm ss`), formatted with `Intl.DateTimeFormat` parts. A pattern holding any other letter is a schema error. This avoids a locale-dependent date parser and a regex over file data. The locale comes from the options, then the schema, then `pt-BR`.

### D7. Validation shares the marker reader with fill

`validateTemplate` and `fillTemplate` call the same marker collector, so a template that validates cannot fill differently. Fill runs validation first and rejects on any `error` problem.

### D8. Limits

Defaults: 10,000 elements per list, 4 nesting levels, 200,000 filled blocks and rows, 32,768 characters per string (`MAX_BOUND_VALUE_LENGTH`), 10,000 markers per template, 10 MB per image. A caller can lower each limit, never raise it. Fill counts output blocks before it expands a list, so it refuses before it allocates.

### D9. `{{ path }}` text keywords are scalar field markers

Developers who already use `{{ key }}` templates want to keep them for simple values. The `template` lane reads keywords with its own scanner. It does not use the Angular `keywords` code, because that code needs a live editor and `core` cannot import an adapter.

- The scanner projects each paragraph to text across runs and scans it once, left to right, with no regex. The grammar is `{{`, optional spaces, a data path (the `dx:` path grammar), optional spaces, `}}`.
- A keyword is a field marker of kind `keyword`. It uses the schema type and format of its path. Inside a `dx:list` prototype, a relative path reads the current element, as `dx:field` does.
- Fill replaces the keyword text range with the value in one text op. The value takes the run formatting of the first character of the keyword. All keywords fill in one pass, so a value that holds `{{ b }}` is not filled again.
- A missing value empties the keyword and adds `missing-value`, as for `dx:field`. `strict: true` rejects.
- A keyword that crosses a content control, field, or hyperlink boundary stays as text. Validation reports the warning `invalid-keyword`.
- Text between `{{` and `}}` that is not a valid path stays as text, with no problem. This keeps ordinary braces safe.
- `keywords: false` in the fill options turns the scan off.

Alternative: reuse `findDocxKeywords` from the Angular adapter. Rejected: it reads an open editor, and the worker path has no editor.

### D10. The Angular component fills from inputs

`<docx-editor>` gets four inputs: `template` (DOCX bytes), `reportData` (a plain object), `reportSchema` (optional), and `reportOptions` (optional fill options). It gets two outputs: `reportFilled` with the warnings and `reportFailed` with the rejection.

- When `template` is set, the component ignores `document`. When `template` is set and `reportData` is not, the component waits and shows the loading state.
- The component fills through a `DocxReportFiller` function. The default filler imports `@docx-editor.dev/core/template` on first use and calls `fillTemplate` on the main thread, outside the Angular zone. `provideDocxReportFiller(filler)` replaces it, for example with a function that posts to a Web Worker.
- A new `template`, `reportData`, `reportSchema`, or `reportOptions` reference starts a new fill. It aborts the previous fill through its `AbortSignal`. Only the latest result opens.
- The filled bytes open through the same path as the `document` input, in `edit` mode by default. Markers are removed by default, so the user edits an ordinary document. Undo starts empty.
- DOCX output is `save()`. PDF output is the existing PDF export over the current document. Both include the edits of the user.
- The outputs re-enter the zone, like `change`. The component works with and without zone.js.

Alternative: the host fills and passes the bytes to `document`. This still works, and the guide shows it for batch jobs. It is not the main path, because each host would repeat the fill, abort, and failure wiring.

### D11. A row-level list wraps a band of rows

A report band is several rows: a group header row, the detail rows, and a group footer row. A row-level `dx:list` wraps one or more consecutive rows of one table, and all of them are the prototype. Inside it, a row-level `dx:list`, `dx:if`, or `dx:unless` wraps a subset of those rows. So "date → sale → product" is three nested row-level lists in one table, and the column widths stay the same for every band.

Word already models this: the row-level `w:sdtContent` holds one or more `w:tr` and nested row-level `w:sdt`. A `w15:repeatingSectionItem` can hold several rows too, so the clone routine copies a list of rows, not one row.

- Expansion runs outermost first (D4): fill clones the outer band once for each outer element, then expands the inner lists of each copy against that element, then fills the fields.
- A `w:vMerge` that starts inside a band and continues outside it is `unsupported-prototype-content`.
- A subreport with other columns (products under a sale) is either a nested row-level list with its own rows, or a nested table in a merged cell of the band. Both are valid.

Alternative: one block-level list per group, each with its own small table. Rejected as the main path: every group repeats the table setup, and the column header cannot repeat with `w:tblHeader` across groups. It still works, and validation accepts it.

### D12. Data helpers, not template expressions

Report designers group a flat dataset and sum inside the report. This change keeps the template free of expressions (Non-Goals) and adds two pure functions to the `template` lane:

- `groupRows(rows, { groups, items, sum, count })` nests flat rows into group levels. `groups` is an ordered list of `{ by, as }`: `by` is the key field, `as` is the name of the list of groups. A new group starts when the key changes from the previous row, as a group band does. The API therefore sorts the rows. Each group holds `key`, the fields of its first row, its child list, and `totals` with the count and the sums. The root holds the first level list and the grand `totals`.
- `attachRows(parents, children, { on, as })` puts each child row under the parent row with the same `on` value, in child order, as a subreport link does. It returns new objects and keeps the inputs unchanged.
- Sums read finite numbers only and round to the declared decimal places (2 by default), so `0.1 + 0.2` gives `0.3`. A value that is not a finite number adds a `type-mismatch` warning and counts as 0.
- Both functions read own properties only, refuse key and list names `__proto__`, `constructor`, and `prototype`, and cap their input at 200,000 rows and 3 group levels. Output objects have no inherited keys.

The helpers live in the `template` lane, not in the Angular adapter, so a worker or a Node.js job uses the same code.

Alternative: aggregate markers such as `dx:sum:products.total`. Rejected: they bring back an expression language, and the sum then depends on which rows the template shows.

## Risks / Trade-offs

- [A fill sends many tree ops in one transaction, and an op whose cost grows with the document makes the fill quadratic] → Task 4 measured it: the cause was a per-op identity scan, the marker cleanup order, and a whole-table merge check, not the value writes. The fixes made the fill linear. The remaining gap to the target is an open issue in `notes/open-issues.md`.
- [Word rejects a clone with a duplicate identity] → The identity test checks uniqueness over the whole package. A manual Word open check is part of the fixture tasks.
- [HarfBuzz or font loading fails inside a Web Worker] → Task 5 proves the worker path first. The fallback is the main thread with a progress indicator in the example.
- [Output is not byte-deterministic because of zip timestamps or map order] → Task 4 tests two fills for byte identity; fix the writer inputs if needed.
- [Developers author a vertical merge that crosses a list row] → Validation refuses it with `unsupported-prototype-content` before the template ships.
- [`w15:repeatingSection` is unknown to LibreOffice and Word 2010] → Default output removes all markers, so the filled DOCX and the PDF hold no `w15` repeating section.

- [A new `reportData` replaces a report that the user edited] → The input documentation and the guide state it. The host sends new data only on an explicit user action.
- [A fill of 5,000 rows on the main thread blocks the UI] → The example and the guide use `provideDocxReportFiller()` with a Web Worker for large reports.
- [Literal `{{` text in a template fills by mistake] → Only a valid path between the delimiters is a keyword. A host can set `keywords: false`.
- [`@docx-editor.dev/core/template` grows the main bundle] → The default filler imports it on first use only.

- [A group header row ends at the bottom of a page with its detail rows on the next page] → The template sets `w:cantSplit` and `w:keepNext` on the header row paragraphs. Task 3.9 checks that the engine keeps the rows together; if not, the gap is recorded as an open issue.
- [The API returns rows that are not sorted by the group keys] → `groupRows` makes a new group on each key change, which shows the same date twice. The guide states the sort rule, and the example sorts in the mock API.

## Migration Plan

No migration. The change adds a lane, an export, and optional component inputs. A host that does not set `template` sees no change. The two repeating section ops change from `unsupported` to working behavior; callers that expected the refusal get the documented result instead.
