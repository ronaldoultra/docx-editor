# Tasks

## 1. Engine slot and command

- [x] 1.1 Add the command `toggleKeywordsPane` and the snapshot field `showKeywordsPane` in `packages/core/src/contracts/editor.ts`, hold the flag in `createEditorViews` (`docx-editor-view-commands.ts`) next to `toggleRulers`, and update `diagnostic-commands.ts`, `editor-diagnostics.ts`, and `docx-editor-equality.ts`; verify `bun run --filter @docx-editor.dev/core build` passes
- [x] 1.2 Add the facade setter `setKeywordsPaneChrome(): () => void` beside the `createEditorPopupChrome` setters; make `toggleKeywordsPane` refuse with `unavailable` and a translated reason while no pane is registered, and clear `showKeywordsPane` when the last registration disposes; verify the core build passes
- [x] 1.3 Add the slot `insert.keywords` (`ChromeSlotId`, Insert group in `insert-chrome-controls.ts` with `defaultToolbar: true` and `state: { kind: 'command' }`, the `data_object` Material Symbol in `generated-icon-paths.ts`, the command map in `toolbar-commands.ts`, and a `CHROME_MENUS` row after `insert.watermark`); verify `chromeMenuSlots()` lists it and `bun run lint` reports no cap error for `chrome-controls.ts`
- [x] 1.4 Add the `keywords.*` keys (slot label, pane title, open, close, insert, highlight, found, not found, value label, go to, replace, summary parts, empty, viewing-mode reason, unavailable reason) to `packages/core/src/i18n/en.json` and `pt-BR.json`, with the example's Portuguese labels as the `pt-BR` values; verify both files have the same key set with a one-off `node -e` check

## 2. Side panes extraction

- [x] 2.1 Move the navigation and text blocks pane blocks of the `docx-editor.component.ts` template into the internal `packages/angular/src/lib/docx-editor-side-panes.component.ts` (exported `@internal`), forwarding the same inputs and outputs; verify `bun run build:packages` passes and `node local/test-angular-quiet.mjs` passes for the navigation, text blocks, and `docx-editor.component` specs with no spec edits

## 3. Angular keywords pane

- [x] 3.1 Add `DocxEditorKeywordsOptions`, `DocxKeywordKey`, and the `keywordsOption` transform in `packages/angular/src/lib/keywords/keywords-pane-options.ts`, with `@public` TSDoc on each field (`keys`, `values`, `onValuesChange`, `insertKeys`, `open`, `defaultOpen`, `onOpenChange`, `side`, `paneWidth`, `title`, `t`, `onReplace`, `options`); verify `cd packages/angular && bun run build` passes
- [x] 3.2 Add the public `<docx-editor-keywords>` in `packages/angular/src/lib/keywords/keywords-pane.component.ts`: registration through `setKeywordsPaneChrome`, rows as the union of document and host keys, the `linkedSignal` value draft, insert, go-to, the highlight switch, replace with summary and `onReplace`, viewing-mode read-only state, the close button, `--doc-*` tokens, and the shared side pane styles; verify the Angular build passes and `bun run lint` reports no `docx/no-html-sinks` error
- [x] 3.3 Add the `keywords` input to `DocxEditorComponent` (default `true`), render `<docx-editor-keywords>` through the side panes component, and implement `defaultOpen` and the controlled `open` sync with the engine flag; verify `docx-editor.component.ts` stays under 1000 lines and the Angular build passes
- [x] 3.4 Export the new public symbols from `packages/angular/src/public-api.ts` and update the API snapshot (`node scripts/api-extractor.mjs --package @docx-editor.dev/angular --local`); verify the check without `--local` passes and `git diff --stat` shows only the expected snapshot file
- [x] 3.5 Add `packages/angular/src/lib/keywords/keywords-pane.spec.ts` for every scenario of `specs/angular-keywords-pane/spec.md`: Insert menu and toolbar toggle and active state, no document, `keywords: false`, document-only keys, live update, host keys and not-found rows, host values and `onValuesChange`, replace with one undo and `onReplace`, insert without focus loss, highlights removed on close, viewing mode, controlled open, `pt-BR` title, markup label as text, composed pane, and zoneless run; verify `node local/test-angular-quiet.mjs src/lib/keywords` passes
- [x] 3.6 Update `packaged-menus.spec.ts`, `packaged-audit.spec.ts`, and any toolbar snapshot spec for the new `insert.keywords` slot; verify `bun run test:angular` passes
- [ ] 3.7 Document the pane, the `keywords` input, and a service-record example (`values: { person: 'João' }`) in `packages/angular/README.md`; verify the sample compiles as written

## 4. Example

- [ ] 4.1 Remove the "Palavras-chave" button, the `.workspace` wrapper, and `KeywordsPanelComponent` from `examples/angular/src/app/app.component.ts`, delete `examples/angular/src/app/keywords/keywords-panel.component.ts` and its CSS rules, and pass `keywords` with sample keys and values that simulate a service record; place `<docx-editor-keywords>` in the composed variant; verify `bun run --cwd examples/angular typecheck` passes
- [ ] 4.2 Update `examples/angular/e2e/keywords.e2e.ts` to open the pane from Insert > Keywords and from the toolbar, check the pre-filled `João` value, replace, see `João` on the page, and undo; verify `bun run test:e2e:angular` passes after an example build

## 5. Integration checks

- [ ] 5.1 Run `bun run typecheck`, `bun run lint`, `bun run build:packages`, `bun run test:angular`, and `openspec validate angular-keywords-pane --strict`, and verify each passes against the active baseline
