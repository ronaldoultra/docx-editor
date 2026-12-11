# Proposal

## Why

The `template-report-generation` change fills a report template from data, but a person must author the template in Word: the Developer tab, a content control for each marker, and a `dx:` tag typed by hand in the **Properties** dialog. This is slow, a typing error in a tag shows up only at validation, and the person cannot see the report with data until a host fills it. That change lists "an authoring UI" and "a field list panel in the editor" as a later, separate change. This is that change: a report designer inside `<docx-editor>` that creates, checks, and previews the same template files that `fillTemplate` reads.

## What Changes

**Template output stays the same**

- The designer writes an ordinary DOCX with `dx:` content controls and `{{ path }}` keywords, and a separate schema JSON file. Both follow the `report-template-model` contract of `template-report-generation` with no new tag kinds. A template made in the designer opens in Word, and a template made in Word opens in the designer.

**Engine: authoring operations**

- New tree ops that wrap existing content in a content control:
  - `wrapBlocksInContentControl`: wraps consecutive sibling blocks (paragraphs and tables) of one story in a block-level rich text control.
  - `wrapRowsInContentControl`: wraps consecutive rows of one table in a row-level rich text control. A wrap that a vertical merge crosses is refused.
  - `insertContentControl` accepts `picture` when the range holds exactly one inline picture.
- The matching public `DocEdits` and editor commands, with undo, lock rules, and collaboration coverage.

**Engine: template designer lane**

- New functions in the `template` lane (DOM-free):
  - `fieldCatalog(schema?, sample?)`: lists the data paths a template can use, with their type, their list scope, and whether they come from the schema, the sample data, or both.
  - `fieldsInScope(catalog, listPath)`: the paths that a marker can use at a given list depth, written relative to the current element or with `$.`.
  - `inferSchema(sample)`: a first schema from sample data (number, date, boolean, image, text), which the person then corrects.
- A new `editor/template-designer.ts` facade over the open editor:
  - `insertTemplateMarker({ kind, path })` places a marker at the selection with the right level: a field or keyword at an inline selection, a list or condition over the selected blocks or table rows, an image over a selected picture. It sets the `dx:` tag and a readable `w:alias`.
  - `templateMarkers()` returns the live marker outline (kind, path, level, nesting, control id) from the open document.
  - `retagTemplateMarker` and `removeTemplateMarker` change or remove a marker and keep its content.
  - `validateOpenTemplate(schema?)` runs `validateTemplatePackage` over the current revision and maps each problem to a document position.
- Design view: `dx:` controls show their kind and path as a label, and row-level lists show a band bracket beside the rows they repeat.

**Preview with sample data**

- The designer fills the current template revision with sample data through the existing `DocxReportFiller`, and shows the result read-only. The design document, its selection, and its undo history stay unchanged. Preview warnings link back to the marker that caused them.

**Angular**

- A new standalone `<docx-report-designer>` component that wraps `<docx-editor>`:
  - Inputs: `template` (DOCX bytes, or none for a new blank template), `schema`, `sampleData`. Outputs: `templateChange` with the DOCX bytes and the schema JSON on save.
  - A **Fields** pane: the field catalog as a tree, filtered by the list scope at the caret. A click inserts a field marker at the caret.
  - A **Structure** pane: the marker outline. A click selects the marker in the document. Commands wrap the selection as a list, a condition, or an image.
  - A marker inspector: edits the path, the kind, and the schema format of the field (type, decimals, currency, date pattern, boolean labels).
  - A **Problems** pane: live validation results. A click moves to the problem.
  - A **Design** / **Preview** switch.
- New chrome slots in a `report` group (`report.insertField`, `report.wrapList`, `report.wrapCondition`, `report.wrapImage`, `report.preview`), so other adapters can reuse the commands.
- New strings in `packages/core/src/i18n/en.json` and `pt-BR.json`.

**Example and docs**

- A "Report designer" page in `examples/angular` that opens the "Sales by date" template with its sample data, and that starts a new blank template.
- A "Design a report template" section in `docs/guides/report-templates.mdx`.

**Out of scope**

- Data source connections, queries, or a data dictionary from a server. The host gives the schema and the sample data.
- Expressions, calculated fields, and aggregates. The `template-report-generation` non-goals stay.
- Drag and drop from the **Fields** pane into the document. Click to insert is the first gesture.
- Native `w15:repeatingSection` authoring. The designer writes the plain rich text list form (D2 of `template-report-generation`), and it reads both forms.
- The schema inside the DOCX package. The schema stays a separate file.
- Adapters other than Angular. They can use the core facade and the chrome slots later.

## Capabilities

### New Capabilities

- `content-control-wrap-authoring`: the block, row, and picture wrap ops that create a content control around existing content, their refusals, undo, and collaboration rules.
- `report-field-catalog`: the field catalog from a schema and sample data, list scopes, relative and root paths, and schema inference.
- `report-template-designer`: the editor facade that places, lists, changes, and removes `dx:` markers, live validation mapped to positions, the design view labels and band brackets, and the sample-data preview.
- `angular-report-designer`: the `<docx-report-designer>` component, its panes, inspector, inputs, outputs, and chrome slots.

### Modified Capabilities

None. The capabilities of `template-report-generation` are not archived yet, and this change adds no new rule to them. It depends on that change: it reads templates with `collectTemplateMarkers` and `validateTemplatePackage`, and it previews with `fillTemplate` and `DocxReportFiller`.

## Impact

- `packages/core/src/store/store/`: the two wrap ops and the picture case of `insertContentControl` (`tree-op-types.ts`, `tree-op-kinds.ts`, `tree-op-validate-controls.ts`, a new `tree-op-content-control-wrap.ts`), the revision counter, and the collaboration coverage contract.
- `packages/core/src/contracts/document.ts` and `types.ts`: the new `DocEdits` and the `picture` insertable type.
- `packages/core/src/template/`: `template-catalog.ts` and `template-infer-schema.ts`.
- `packages/core/src/editor/`: `template-designer.ts`, the `report` chrome group in `chrome-controls.ts`, and the marker label and band bracket paint in the content control chrome. The `editor` lane gets a type and lazy value edge to `template`; this edits the lane DAG in `docs/architecture/production-engine-packages.md`.
- `packages/angular/src/lib/report-designer/`: the new component and its panes, exported from the public API.
- `packages/core/src/i18n/en.json` and `pt-BR.json`: the designer strings.
- `examples/angular` and `docs/guides/report-templates.mdx`.
- No new dependencies. No breaking changes.
