# Proposal

## Why

Applications need to generate reports, such as an order with a product listing or a sales report grouped by date with a product subreport for each sale, from a ready-made DOCX template and data that the client already holds. The host application selects and loads all data through its own API, already calculated, and gives it to the `<docx-editor>` component. The engine can type, lock, and set content controls, and it can export PDF in browsers and Node.js. But it has no way to repeat a block or a table row for each item of a list, and no way to fill a template from data in one call.

`addRepeatingSectionItem` and `removeRepeatingSectionItem` are in the public `DocEdits` vocabulary, but `tree-op-apply.ts` refuses both with `unsupported`. The `{{ key }}` keywords of `angular-document-keywords` replace scalar text in a live Angular editor only. They cannot repeat content, they do not run without an editor, and text delimiters break across runs that Word splits.

## What Changes

**Repeating sections in the engine**

- Type `w15:repeatingSection` and `w15:repeatingSectionItem` content controls at block and row level.
- Implement `addRepeatingSectionItem` and `removeRepeatingSectionItem`. A new item clones the prototype item with fresh identities. These ops stop refusing with `unsupported`.

**Report templates**

- A report template is an ordinary DOCX. Developers author it in Word with content controls whose `w:tag` follows a small grammar: `dx:field:<path>`, `dx:list:<path>`, `dx:if:<path>`, `dx:unless:<path>`, `dx:image:<path>`.
- Templates can also hold `{{ path }}` text keywords for scalar values. A keyword fills like `dx:field`: it uses the same path grammar, the schema format, and the missing-value rules. Lists, conditions, and images need `dx:` controls.
- An optional JSON template schema, shipped beside the template, declares the type and format of each path: text, number, currency, date, boolean, image.
- A new DOM-free lane `template` (`@docx-editor.dev/core/template`) exposes:
  - `validateTemplate(template, schema?)`: reports structural problems before a template ships.
  - `fillTemplate(template, data, options?)`: returns the filled DOCX bytes and a list of warnings, or a typed rejection.
- A row-level `dx:list` can wrap one or more consecutive table rows, such as a group header row, the detail rows, and a group footer row. It can hold another row-level list. This gives the banded layout of report designers (group header, detail, group footer) in one table.
- Fill repeats lists (table rows or blocks, nested to a fixed depth), removes conditional blocks, places formatted values and images, and removes the `dx:` controls from the output by default.
- Values are formatted for a locale (`pt-BR` by default) with no expression language. The template does not calculate.
- Two pure data helpers prepare flat API datasets for a template: `groupRows` nests rows into group levels with a count and sums for each group and for the whole set, and `attachRows` puts the rows of a detail dataset under their master rows. The host can also send data that is already nested and summed.

**Angular component**

- `<docx-editor>` gets the inputs `template`, `reportData`, `reportSchema`, and `reportOptions`. When `template` and `reportData` are set, the component fills the template and opens the filled report. The report is fully editable.
- A new `reportData` or `template` value fills the report again and replaces the open document. Edits and undo history of the previous fill are lost.
- The outputs `reportFilled` (with the fill warnings) and `reportFailed` (with the typed rejection) tell the host the result.
- The filled report downloads as DOCX through `save()` and as PDF through the existing PDF export. Both include the edits of the user.
- By default the component fills on the main thread. `provideDocxReportFiller()` lets a host fill in a Web Worker.
- The component does not fetch data. The host calls its API and passes the result.

**Report PDF**

- A filled report exports to PDF through the existing `exportPdf`, with no control chrome and no placeholder prompt text.
- The `template` lane and the `pdf` lane run in a Web Worker, so a host can generate a report without blocking its UI thread.

**Out of scope**

- An authoring UI for end users. Developers author templates in Word.
- A confirmation before a new fill replaces an edited report. The host decides when to send new data.
- Expressions, aggregates, or calculations in the template. Sums and counts come from the data or from `groupRows`.
- Totals per page ("carried forward") and a group header that repeats when a group breaks across pages.
- A field list panel in the editor for template authoring. It is a later, separate change.
- Embedding the schema in the DOCX package, and importing `{{ key }}` keyword templates.

## Capabilities

### New Capabilities

- `content-control-repeating-sections`: typed `w15:repeatingSection` controls at block and row level, and the add and remove item operations with identity rules for clones.
- `report-template-model`: the `dx:` tag grammar, data paths, the template schema, and template validation.
- `report-template-fill`: how a template and a data object become a filled DOCX: lists, multi-row groups, conditionals, values, images, formatting, missing data, limits, output cleanup, and the `groupRows` and `attachRows` data helpers.
- `report-pdf-generation`: the PDF output of a filled report, its fonts, and running generation off the UI thread.
- `angular-report-template`: the `<docx-editor>` inputs and outputs that fill a template from host data, the editable filled report, a new fill, and DOCX and PDF output.

### Modified Capabilities

None. `angular-document-keywords` stays as it is. It serves live keyword replacement in an open editor, which this change does not replace. Report `{{ path }}` keywords fill in the `template` lane, before the document opens, with their own scanner.

## Impact

- `packages/core/src/store/`: repeating section typing in `package/content-control-nodes.ts`, the two ops in `store/tree-op-apply.ts` and `store/tree-op-content-controls.ts`, and an identity allocator for cloned content.
- New lane `packages/core/src/template/`, a new entry in `packages/core/src/__tests__/core-lane-graph.ts` (edges: `store`, `contracts` types), a DOM-free `tsconfig.json`, and an update to `docs/architecture/production-engine-packages.md`.
- `packages/core/package.json`: a new `./template` export.
- `packages/angular`: the report inputs and outputs on `docx-editor.component.ts`, a report fill module, `provideDocxReportFiller()`, and their specs. `@docx-editor.dev/core/template` loads only when `template` is set.
- `packages/core/src/i18n/en.json` and `pt-BR.json`: the message for a failed fill.
- `examples/angular`: a "Sales by date" report example. The example loads flat sales, product, and payment datasets from a mock API, prepares them with `groupRows` and `attachRows`, passes them to `<docx-editor>`, and fills in a Web Worker.
- `docs/guides/`: a guide for authoring report templates in Word.
- No new dependencies. No breaking changes. The two repeating section ops change from a refusal to working behavior.
