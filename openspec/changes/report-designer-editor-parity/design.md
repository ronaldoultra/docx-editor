# Design

## Context

- `report-designer.component.ts` (427 lines) hosts its own `docxEditorRoot` with `docxEditorMenu`, `docxEditorToolbar`, `<docx-editor-viewport>`, `<docx-editor-content>`, and `docxEditorContextMenu`. It passes only `document`, `mode`, `colorMode`, and `translate` to the root, and no `popups`.
- `<docx-editor>` (`docx-editor.component.ts`, 977 lines, lint cap 1000) adds the chrome band, rulers, font notice, side panes, header and footer chrome, notes chrome, page number, loading overlay, open failure dialog, and the packaged popups (`packagedPopups`). It already has the content slots `docxTitleBarLeft`, `docxTitleBarRight`, `docxLoadingIndicator`, and `docxOpenFailureActions`.
- `ReportDesignerState` and `ReportDesignerPreview` read the engine through two functions: `editor()` and `revision()`. They do not depend on how the root is built.
- `DocxEditorComponent.getEditor()` reads `root()?.context.editor()`, so it is reactive inside a `computed`.
- Preview today removes `<docx-editor-content>`, so the engine detaches and keeps its caret and undo history (design D7 of `2026-12-03-report-template-designer`). Then a second read-only root opens the filled bytes.

## Goals / Non-Goals

**Goals:**

- Parity by construction: a new feature of `<docx-editor>` reaches the designer with no change in the designer.
- Parity of inputs by a test, because forwarded inputs are the one part that construction cannot give.

**Non-Goals:**

- A designer for other frameworks. Only the Angular adapter has the designer.
- New editing features. This change moves existing ones into the designer.
- A change in `core`.

## Decisions

### D1. The designer renders `<docx-editor>`

The design view is one `<docx-editor mode="edit">` with `[document]="template() ?? 'blank'"`. The designer reads the engine with `editorRef().getEditor()`. For `revision()`, `DocxEditorComponent` gets an `@internal` signal `editorContext` that returns the root context or `null`. The designer is in the same package, so an internal member is enough, and the public API does not grow.

File > Save goes through `[menu]="{ saveHandler: menuSave }"`, so it returns the template and the schema, as now.

Alternatives:

- Keep the composition and add the missing parts. Rejected: each later feature needs a copy, and the gap comes back. The parts also have options (`packagedPopups`, `packagedContextMenu`, `showRulers`) that a copy must repeat.
- Make the designer a mode of `<docx-editor>` (`reportDesign` input). Rejected: `<docx-editor>` is at its line cap, and the panes would load for every host.

### D2. Two workspace slots in `<docx-editor>`

New public directives `ng-template[docxWorkspaceStart]` and `ng-template[docxWorkspaceEnd]` in a new file `workspace-slots.directive.ts`, read with `contentChild`, as the title bar slots are. `<docx-editor>` renders them in `docx-ng-workspace`, before and after `<docx-editor-viewport>`, only while `chrome()` is true. The workspace is a flex row that follows `chromeDir()`, so the start pane moves to the right in a right-to-left interface.

Each outlet sets `ngTemplateOutletInjector` to the injector of the root directive. So a pane can call `injectDocxEditor()` and the other `inject...()` functions, although the host declared the template outside the root. The report panes take `[state]` and do not need this, but host panes do.

Alternatives:

- Put the report panes in `docx-editor-side-panes`. Rejected: those panes are inside the viewport and scroll with the pages.
- Content projection with `<ng-content select>`. Rejected: projected content keeps the injector of the host, so a pane cannot see the root.

### D3. Forwarded inputs and the parity test

The designer declares each forwarded input with the same name, type, and default as `<docx-editor>`, and binds it on the inner `<docx-editor>`. The exclusions, with reasons:

| `<docx-editor>` member | Reason |
| --- | --- |
| `document` | The designer opens `template`. |
| `template`, `reportData`, `reportSchema`, `reportOptions`, `reportFilled`, `reportFailed` | The designer fills only in preview, with `sampleData` and `schema`. |
| `mode` | Design view is always `edit`, and preview is always `view`. |
| `chrome` | The designer needs the chrome for its panes. |

`report-designer-parity.spec.ts` reads both components with `reflectComponentType` and checks that each `<docx-editor>` input and output is in the designer or in the exclusion table. The table lives in the spec, so a new exclusion needs a reason in review.

Alternatives:

- One `editorOptions` object input. Rejected: hosts already know the `<docx-editor>` input names, and an object input loses the per-input change detection of signals.

### D4. Preview hides the design editor

In preview, the design `<docx-editor>` stays in the DOM with `hidden` and `inert`. The engine, the caret, and the undo history stay, with no detach. A second `<docx-editor mode="view">` opens the filled bytes. It gets the same forwarded display inputs (`fonts`, `zoom`, `colorMode`, `locale`, `translate`), the designer's `i18n` and `title`, and a `menu` of `false`. Its only workspace pane is the **Problems** pane in `docxWorkspaceEnd`, because the fill warnings show there. Return to design view destroys the preview editor and removes `hidden`, then focuses the design editor.

`inert` stops focus, input, and the document-level keymap from reaching the hidden editor. The designer's own Ctrl+Alt+P listener stays on the frame's document, as now.

Alternatives:

- Destroy the design editor in preview. Rejected: the undo history goes away.
- Detach the engine with `editor.detach()`. Rejected: `<docx-editor-content>` attaches it again on the next render, and the designer cannot control this from outside `<docx-editor>`.

### D5. The mode bar stays outside `<docx-editor>`

The **Design** / **Preview** switch, the status, the cancel button, and the failure message stay in the designer's mode bar above the editor. The bar must show in both views, and the title bar of the design editor is hidden in preview. The mode bar keeps the `docx-editor` scope class, and the designer frame drops it, so the scoped styles do not nest.

### D6. Line caps

`docx-editor.component.ts` has 977 lines. The slot directives go in a new file. The workspace template moves to a new internal component `docx-editor-workspace.component.ts` that renders the side panes, header and footer chrome, notes chrome, content, vertical ruler, context menu, page number, loading overlay, and the two host panes. This frees about 50 lines in `docx-editor.component.ts`.

## Risks / Trade-offs

- [A hidden editor still runs layout work after a font load or a resize] → The pages are hidden, so the work is cheap. The test of D4 checks that no input reaches it while it is `inert`.
- [Nested `.docx-editor` scope classes change the styles of the panes] → D5 keeps one scope class for each subtree. A spec checks that the panes keep their computed widths.
- [The designer's `data-testid` values change] → They are not public API. The example and the e2e tests use them, so task 4 updates both.
- [A forwarded input with a different default changes the designer] → The parity spec also compares the defaults where `reflectComponentType` cannot: a host-less render of both components with no inputs, and a check of each forwarded signal value.
- [The `<docx-editor>` loading overlay and open failure dialog now show in the designer] → This is the intended parity. A template that fails to open now shows the dialog in place of blank pages.

## Migration Plan

No host migration. The public inputs, outputs, and methods of `<docx-report-designer>` stay, and new inputs are optional. Rollback is a revert of the designer component and the two slot directives.
