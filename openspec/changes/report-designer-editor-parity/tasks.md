# Tasks

## 1. Workspace slots in `<docx-editor>`

- [x] 1.1 Move the workspace template of `docx-editor.component.ts` into an internal `docx-editor-workspace.component.ts` with no change in output (design D6). Verify: `node local/test-angular-quiet.mjs` passes the existing `docx-editor.component.spec.ts`, `viewport-content.spec.ts`, and `packaged-*.spec.ts`, and `bun run lint` reports no `max-lines` error.
- [x] 1.2 Add `DocxWorkspaceStartDirective` and `DocxWorkspaceEndDirective` in `workspace-slots.directive.ts`, render them with the root injector, and export them from `public-api.ts` (design D2). Verify: a new `workspace-slots.spec.ts` covers the three scenarios of "Host panes beside the pages" and a pane that calls `injectDocxEditor()`.
- [x] 1.3 Add the `@internal` `editorContext` signal to `DocxEditorComponent` (design D1). Verify: `packaged-api.spec.ts` still passes, and the API report of `bun run build:packages` shows no new public member except the two directives.
- [x] 1.4 Document the two slots in the Angular adapter guide under `docs/guides/`, with one code sample. Verify: the sample compiles in `examples/angular`.

## 2. Designer on `<docx-editor>`

- [x] 2.1 Replace the composition in `report-designer.component.ts` with one `<docx-editor>`: the **Fields** pane in `docxWorkspaceStart`, the other panes in `docxWorkspaceEnd`, and File > Save through `menu.saveHandler` (design D1). Verify: `report-designer.component.spec.ts`, `report-designer-adapter.spec.ts`, and the pane specs pass, with test ids updated where the DOM moved.
- [x] 2.2 Move the `docx-editor` scope class from the designer frame to the mode bar, and fix the pane styles (design D5). Verify: a spec checks the computed width of the start and end panes, and the designer page of `examples/angular` looks the same in light and dark mode.
- [x] 2.3 Add specs for the parity scenarios of "Same editing features as the text editor": the table context menu, a footer opened for editing with a **Page number** field, and the content control popup. Verify: the three specs pass.

## 3. Forwarded inputs and parity test

- [x] 3.1 Declare and bind each forwarded `<docx-editor>` input and output on the designer, with the same name, type, and default (design D3). Verify: the "Host fonts" and "Author of edits" scenarios pass as specs.
- [x] 3.2 Add `report-designer-parity.spec.ts` with the exclusion table of design D3. Verify: the spec passes, and it fails when you add a test input to `<docx-editor>` (check by hand, then revert).
- [x] 3.3 Update the inputs table of `docs/guides/report-templates.mdx`. Verify: each forwarded input is listed or the guide points to the `<docx-editor>` inputs.

## 4. Preview with a second editor

- [ ] 4.1 Change `ReportDesignerPreview` and the template so preview hides the design editor with `hidden` and `inert` and opens a second `<docx-editor mode="view">` (design D4). Verify: `report-designer-preview.spec.ts` passes, plus a new spec for "Return from preview keeps the design state" and a spec that a key press in preview does not reach the hidden editor.
- [ ] 4.2 Update the Angular e2e tests and the example page for the new test ids. Verify: `bun run build:packages`, an example build, and `bun run test:e2e:angular` pass.

## 5. Integration

- [ ] 5.1 Run the verify set of `AGENTS.md`: `bun run typecheck`, `bun run lint`, `bun run build:packages`, `bun run test:core`, `bun run test:angular`, and `openspec validate report-designer-editor-parity --strict`. Verify: each command passes, or each failure is in the non-clean baseline of the active change.

## Workflow follow-up

- Do tasks 4.5 and 4.6 of `report-designer-priorities` (the **System** group of the **Fields** pane) after this change, because a page field goes in a header or a footer, and the designer gets that chrome here.
- Archive the change after review.
