# Proposal

## Why

The "Palavras-chave" panel and the button that opens it live only in `examples/angular`. A host that uses `<docx-editor>` gets no keyword UI unless it copies the example. The editor must own the button and the pane, so that they always work. The host supplies only data: known keys and their values, for example a service record that says `{{ person }}` is `João`.

## What Changes

- Add the chrome slot `insert.keywords`. It shows in the Insert menu (Insert > Keywords) and on the toolbar by default. It runs a new view command, `toggleKeywordsPane`, and the engine snapshot exposes `showKeywordsPane`. This copies the `review.rulers` pattern: the engine holds the open state, and the adapter paints the pane.
- Add a packaged keywords pane to `@docx-editor.dev/angular`: the public component `<docx-editor-keywords>`. It moves the example panel into the library. It lists the placeholders of the open document, takes a value for each key, highlights the placeholders, inserts a placeholder at the caret, goes to each occurrence, and replaces all of them in one undo step.
- Add the `keywords` input to `<docx-editor>`. Its type is `DocxEditorKeywordsOptions | boolean`, and its default is `true`. With no host data, the pane works on the keys that it finds in the document. `false` removes the pane and disables the slot.
- Let the host supply external data through `DocxEditorKeywordsOptions`: known `keys` with labels and descriptions, `values` with `onValuesChange` (for example `{ person: 'João' }` from a service record), `insertKeys`, the open state (`open`, `defaultOpen`, `onOpenChange`), `side`, `paneWidth`, `title`, `t`, `onReplace`, and the delimiter `options`.
- Add the library strings `keywords.*` to `packages/core/src/i18n/en.json` and `pt-BR.json`. The Portuguese labels of the example become the `pt-BR` catalog entries.
- Move the side panes out of `docx-editor.component.ts` into an internal component, so that the file stays under its 1000-line cap.
- Remove the example's own "Palavras-chave" button and panel. The example passes external keys and values to the `keywords` input.
- This change supersedes the non-goal "Adding a packaged keyword UI panel component" in `angular-document-keywords/design.md`.

## Capabilities

### New Capabilities

- `angular-keywords-pane`: The packaged keyword pane of the Angular adapter: the Insert > Keywords and toolbar control that opens it, its behavior with and without host data, host-supplied keys and values, and its editing-mode rules.

### Modified Capabilities

None. The keyword functions of `angular-document-keywords` keep their behavior.

## Impact

- **Core**: `packages/core/src/editor/insert-chrome-controls.ts`, `chrome-controls.ts` (`ChromeSlotId` and `CHROME_MENUS`), `toolbar-commands.ts`, `docx-editor-view-commands.ts`, `contracts/editor.ts` (command and snapshot field), `diagnostic-commands.ts`, `docx-editor-equality.ts`, `editor-diagnostics.ts`, `generated-icon-paths.ts`, `i18n/en.json`, `i18n/pt-BR.json`. The new slot id is public API.
- **Angular**: new `packages/angular/src/lib/keywords/keywords-pane.component.ts` and options, a new side-panes component, the `keywords` input on `DocxEditorComponent`, new exports in `public-api.ts`, `README.md`, and the API snapshot `docs/api/docx-editor-angular/index.api.md`.
- **Example**: `examples/angular/src/app/app.component.ts`, delete `examples/angular/src/app/keywords/keywords-panel.component.ts`, update `examples/angular/e2e/keywords.e2e.ts`.
- **Dependencies**: none.
