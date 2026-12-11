# Design

## Context

See `proposal.md` for the motivation. This change builds on the `template-report-generation` change, which is implemented:

- The `template` lane (`packages/core/src/template/`) reads markers with `collectTemplateMarkers(pkg)` and validates a package with `validateTemplatePackage(pkg, schema)`. Each `TemplateControlMarker` holds its `node` (with a node id), `level`, `story`, and list `prototype`. Each `TemplateProblem` holds a marker index, a path, a part name, and paragraph offsets for keywords.
- `fillTemplate` and the `DocxReportFiller` seam of the Angular adapter (`packages/angular/src/lib/report/`) fill on the main thread or in a Web Worker.
- The store has `insertContentControl` (inline, one paragraph, no `picture`), `setContentControlProperties` (tag, alias, lock), and `removeContentControl` with `keepContent`. It has no op that wraps blocks or rows.
- The `editor` lane reaches `pdf` through a lazy `import()` only. The `template` lane has value edge `store` and type edge `contracts`.
- Content control chrome already paints boundaries ("show all") as page furniture.

Constraints from `AGENTS.md`: the tree store is the only write path; ProseMirror stays in `binding`; `max-lines` caps; chrome slot ids are public API; user text comes from the i18n catalogs; every file value is attacker-controlled.

## Goals / Non-Goals

**Goals:**

- A person who does not know the `dx:` grammar authors a valid template with clicks, and sees the result with sample data, in one screen.
- Every designer action is one ordinary tree transaction, so undo, collaboration, and save need no special case.
- Core holds all designer logic. The Angular component is panes and wiring only, so a Vue or React designer later reuses the core facade.

**Non-Goals:**

- No new template grammar, no designer metadata in the DOCX, and no change to fill behavior.
- No live preview while typing. Preview is an explicit switch, because a fill of a large sample is not free.
- No multi-user design session rules beyond what the collaboration op coverage already gives.

## Decisions

### D1. Two new store ops for wraps, and `picture` on the existing insert

`wrapBlocksInContentControl { firstBlockId, lastBlockId, type?: 'richText', tag?, alias?, lock? }` and `wrapRowsInContentControl { tableId, firstRowId, lastRowId, tag?, alias?, lock? }` move existing nodes into a new `w:sdt`. They live in a new `store/store/tree-op-content-control-wrap.ts`, next to `tree-op-content-control-insert.ts`, and use the same id minting. A tree op runs against one part, so the block op names no story; the story is the part of the transaction. The row op reuses the vertical merge check of the clone routine (task 1.6 of `template-report-generation`), so a wrap and a fill refuse the same tables.

`insertContentControl` accepts `type: 'picture'` only over a range that holds exactly one inline drawing run. The image part already exists, so the reason that `InsertableContentControlType` excludes `picture` does not apply.

Alternatives:

- One generic `wrapInContentControl` with a level argument. Rejected: block and row ranges have different addresses and different refusals, and a union makes the validator branch on every field.
- Build the controls in the designer facade from `deleteBlock` and `insertBlocks`. Rejected: the node ids change, so the selection, comments anchors, and collaboration addresses of the wrapped content break.

### D2. The designer facade lives in `editor/`, the pure logic in `template/`

- `template/template-catalog.ts` (`fieldCatalog`, `fieldsInScope`) and `template/template-infer-schema.ts` (`inferSchema`) are pure and DOM-free. A Node.js tool can list fields too.
- `editor/template-designer.ts` exposes `createTemplateDesigner(editor)`: `insertTemplateMarker`, `wrapTemplateMarker`, `templateMarkers`, `retagTemplateMarker`, `removeTemplateMarker`, `validateOpenTemplate`, and `scopeAt(selection)`. It reads the current package from the session store, so no save and reread is needed.
- The `editor` lane takes a lazy `import()` edge to `template`, the same pattern as `pdf`. A host that never opens the designer never loads the lane. This edits the DAG in `docs/architecture/production-engine-packages.md` and `core-lane-graph.ts`.

Alternative: put the facade in the Angular adapter. Rejected: the adapter must not import private lanes, and other adapters would repeat it.

### D3. The list scope comes from the marker ancestry, not from the catalog

`scopeAt(selection)` walks from the caret node to the root and collects the `dx:list` controls it crosses. The scope is the joined list paths with `[]`, such as `dias[].vendas[]`. `fieldsInScope` then filters the catalog. A path written in the template is relative to the innermost list, as the fill lookup reads it. This keeps the designer and the fill in agreement, because both read the same ancestry.

### D4. Readable titles and tags are set together

Each designer action sets `w:tag` (the contract) and `w:alias` (the title that Word shows, such as `Lista: vendas` in `pt-BR`). A rename changes both in one `setContentControlProperties`. The title is translated at insert time and is free text, so a later rename in Word of the title alone does not break the template.

### D5. Validation runs on a debounced snapshot of the current revision

After each committed transaction, the facade waits 500 ms with no new change, then runs `validateTemplatePackage` over the current package of the store. It runs on the main thread: validation walks markers only and does not fill. A result for an older revision is dropped. Problems map to positions through the node id of the marker and the session's paragraph index.

Alternative: validate in the report worker. Rejected for now: the worker would need the package bytes on each change. Revisit if a 300-page template takes more than 50 ms to validate (task 3.7 measures it).

### D6. Labels and band brackets are chrome, not content

The design view paints a label (kind and path) on the start edge of each `dx:` control, and a bracket in the page margin for row-level markers, nested by depth. They are `contenteditable=false` furniture with `data-docx-marker`, like the caret element, so selection, save, and PDF export skip them. Their colors are `--doc-*` tokens in the core stylesheet. The design view is a surface option (`templateDesign: true`) that the designer sets; a plain editor never paints them.

### D7. Preview fills a snapshot and opens it in a second, read-only editor

Preview serializes the current revision, calls the configured `DocxReportFiller` with the sample data and the schema, and opens the bytes in a second editor instance with `mode: 'view'`. The design editor is detached with `detach()` and kept, so its selection and undo history stay. Returning to design view destroys the preview editor and calls `attach(el)` on the design editor.

Alternatives:

- Fill into the same editor and undo afterwards. Rejected: a fill is about 100,000 ops for a large sample, and the undo history would hold them.
- Overlay the values on the design pages. Rejected: a list changes the page layout, so the overlay would not match the report.

### D8. The schema is edited as data in the component, written by `save()`

The schema in the inspector is an immutable object in a signal. Each format change produces a new schema object and re-runs validation with it. `save()` returns the bytes of the design editor and the schema with the paths that the template uses. A used path with no format gets the type from `inferSchema`. Unused schema entries stay, because the host may share a schema across templates; validation reports them as the existing `unused-field` warning.

### D9. Angular component composition

`packages/angular/src/lib/report-designer/` holds `report-designer.component.ts` (layout, inputs, outputs, `save()`), `fields-pane.component.ts`, `structure-pane.component.ts`, `marker-inspector.component.ts`, `problems-pane.component.ts`, and `report-designer-state.ts` (signals over the core facade). The component hosts a `docxEditorRoot` with the existing viewport and toolbar, so the designer keeps all editing chrome. The panes use the side pane layout of `docx-editor-side-panes.component.ts`. Each file stays under 1,000 lines.

## Risks / Trade-offs

- [A wrap moves nodes that a remote peer edits at the same time] → The wrap ops get collaboration coverage like the other control ops; a conflicting remote edit rebases or refuses with `TreeBindingRejection`.
- [Validation on each change costs time in a large template] → Debounce (D5), drop stale results, and measure in task 3.7.
- [A person selects a range that is part rows and part text after the table] → `wrapTemplateMarker` refuses with `invalid-level` and the chrome slot shows the reason before the click.
- [Preview with a large sample blocks the UI] → The example and the guide use the Web Worker filler; the preview shows the loading state and can be cancelled through the filler `AbortSignal`.
- [A template from Word holds a native repeating section that the designer cannot wrap again] → The designer reads and keeps it; rename and remove work on it; new lists use the content form (spec).
- [Sample data holds personal data] → The designer never sends the sample out of the page. The example uses fictional names only.

## Migration Plan

No migration. The change adds two store ops, a `picture` case to `insertContentControl`, new lane functions, a new facade, a new chrome group, and a new Angular component. A host that does not use the designer sees no change. Rollback is the removal of the new component and facade; the store ops are additive.

## Open Questions

- The exact label text for each kind in `pt-BR` (for example "Lista", "Se", "Se não", "Imagem", "Campo"). This changes only the i18n catalogs.
- Whether the **Fields** pane also shows the schema-only entries that the template does not use in a separate group. This changes only the pane layout.
