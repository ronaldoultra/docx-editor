# Tasks

## 1. Applied record and restore function

- [x] 1.1 Add a spec in `packages/angular/src/lib/keywords/keywords.spec.ts` that replaces `{{ person }}` in suggesting mode and reads `getParagraphs()`; confirm whether `acceptedText` holds the value; if it does not, update `design.md` decision 1 before 1.2; verify with `node local/test-angular-quiet.mjs src/lib/keywords/keywords.spec.ts`
- [x] 1.2 Add `DocxKeywordApplied` and the `applied` field of `DocxKeywordReplaceOutcome` in `keyword-replace.ts`, computing the final `start` per paragraph and reading `paragraphText` after the history group, with `@public` TSDoc; add specs for "Applied values report their new location" and "Refused placeholders are not applied"; verify the keywords specs pass
- [x] 1.3 Add the private edit-window helper (copied from `editWindow`/`mapThrough` in `packages/core/src/editor/text-highlights.ts`, with a source comment), the toggle match, and the `@internal` `mapDocxKeywordsApplied` (`value`, `raw`, `changed`) in `keyword-restore.ts`; add specs for a shift before the entry, an edit after it, an overlap, and a toggle of two entries in one paragraph; verify the keywords specs pass
- [x] 1.4 Add `DocxKeywordRestoreOutcome`, `DocxKeywordRestoreRefusal`, and the public `restoreDocxKeywords` in `keyword-restore.ts`, writing from the end with `replaceAcceptedText` and `expectedText: value` in one history group; add specs for every scenario of "Restore replaced keywords in one undo step"; verify the keywords specs pass
- [x] 1.5 Export the new symbols from `packages/angular/src/public-api.ts`; verify `cd packages/angular && bun run build` passes

## 2. Reactive state

- [x] 2.1 Add the `applied` option (`WritableSignal`), the `applied` and `mode` signals, `DocxKeywordsMode`, `restoreAll()`, and `selectApplied()` to `injectDocxKeywords` in `keywords.ts`; map entries on each `change` with `mapDocxKeywordsApplied` and the paragraphs of the scan; check whether a paragraph inserted before an entry changes its `blockId`; clear the record when no entry paragraph exists; verify the build passes
- [x] 2.2 Make the `highlight` option cover the `value` entry spans in the `values` mode; verify with the spec "Highlights mark the values in the values mode"
- [x] 2.3 Add specs for "Mode follows replace and restore", "Undo clears the values mode", "A new document clears the values mode", undo of a restore back to `values`, `selectApplied` in suggesting mode, a paragraph inserted before an entry, and a zoneless run; verify `node local/test-angular-quiet.mjs src/lib/keywords` passes

## 3. Pane toggle

- [ ] 3.1 Add `keywords.restore`, `keywords.countReplaced`, `keywords.summary.restored`, and `keywords.summary.notRestored` to `packages/core/src/i18n/en.json` and `pt-BR.json`; verify both files have the same key set with a one-off `node -e` check
- [ ] 3.2 In `keywords-pane.component.ts`, create the record signal and pass it to the panel; add the `restore` output and `onRestore` in `keywords-pane-options.ts` with TSDoc; verify the build passes
- [ ] 3.3 In `keywords-panel.component.ts`, switch the button label, `data-mode`, enabled rule, and action on `mode()`; add the restore summary; switch row counts, go-to (through `selectApplied`), and highlights in the `values` mode; verify `bun run lint` reports no `docx/no-html-sinks` or cap error
- [ ] 3.4 Add specs to `keywords-pane.spec.ts` for every scenario of `specs/angular-keywords-pane/spec.md` ("Replace, restore, and replace again", one undo step for each toggle, changed value, undo resets the button, viewing mode, row count and go-to, highlights, `pt-BR` label), and keep the close and reopen case in the `values` mode; verify `node local/test-angular-quiet.mjs src/lib/keywords` passes
- [ ] 3.5 Document the toggle, `restoreDocxKeywords`, and `onRestore` in `packages/angular/README.md`; verify the sample compiles as written
- [ ] 3.6 Update the Angular API snapshot with `node scripts/api-extractor.mjs --package @docx-editor.dev/angular --local`; verify the check without `--local` passes and `git diff --stat` shows only the expected snapshot file

## 4. Example

- [ ] 4.1 Extend `examples/angular/e2e/keywords.e2e.ts`: replace, see `João` and the **Restore keywords** label, restore, see `{{ person }}`, replace again, and undo once; verify `bun run test:e2e:angular` passes after `bun run build:packages` and an example build

## 5. Integration checks

- [ ] 5.1 Run `bun run typecheck`, `bun run lint`, `bun run build:packages`, `bun run test:angular`, and `openspec validate keyword-replace-toggle --strict`, and verify each passes against the active baseline

## Workflow follow-up

- Archive the change with `/opsx:archive` after review.
