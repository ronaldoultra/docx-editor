# Tasks

## 1. Library API

- [ ] 1.1 Add `DocxKeywordOptions`, `DocxKeywordMatch`, `DocxKeywordRefusal`, `DocxKeywordReplaceOutcome`, `DocxKeywordValues`, `findDocxKeywords`, `replaceDocxKeywords`, and `insertDocxKeyword` in `packages/angular/src/lib/keywords/keyword-replace.ts`, with `@public` TSDoc tags, linear-time delimiter scanning, `Object.hasOwn` / `Map` lookup, `beginHistoryGroup()` grouping, `replaceMatch` with `replaceAcceptedText` fallback, and verify `bun run typecheck` passes
- [ ] 1.2 Add `DocxKeywordsInjectOptions`, `DocxKeywordsState`, and `injectDocxKeywords` in `packages/angular/src/lib/keywords/keywords.ts`, with `@public` TSDoc tags, `NgZone.runOutsideAngular` wrapping, and optional `injectHighlights` integration, and verify `bun run typecheck` passes
- [ ] 1.3 Export all new public symbols from `packages/angular/src/public-api.ts` with a TSDoc release tag (`@public`) on each, and verify `bun run typecheck` passes
- [ ] 1.4 Add `packages/angular/src/lib/keywords/keywords.spec.ts` covering: `{{ person }}` and `{{person}}` replacement to `JOÃO`; split XML `<w:r>` runs preserving bold/color formatting; tables, headers, footers, footnotes, and text boxes; single undo restoring all replaced placeholders; single-pass isolation (`{ a: '{{ b }}', b: 'JOÃO' }`); omitted keys staying untouched and listed in `missingKeys`; prototype-pollution keys (`__proto__`, `constructor`, `toString`); suggesting mode tracked replacements; viewing mode refusal; locked content controls skipping without blocking unlocked matches; newline and U+FFFC refusal; `insertDocxKeyword`; and `injectDocxKeywords` reactive signals, highlight cleanup, and zoneless execution. Verify with `bun run test:angular`
- [ ] 1.5 Build `@docx-editor.dev/angular` (`cd packages/angular && bun run build`), and verify that the build passes and that `packages/angular/dist` exports the new symbols
- [ ] 1.6 Document `findDocxKeywords`, `replaceDocxKeywords`, `insertDocxKeyword`, and `injectDocxKeywords` in `packages/angular/README.md` with a short `{{ person }}` -> `JOÃO` example, and verify the sample compiles as written

## 2. Example panel

- [ ] 2.1 Add `examples/angular/src/app/keywords/keywords-panel.component.ts` with Portuguese labels kept strictly in `examples/angular/` (detected keywords list, value inputs, quick-insert buttons for sample keys, highlight toggle, jump-to-match action, and **Substituir palavras-chave** action); mount it in `examples/angular/src/app/app.component.ts` and verify `bun run --cwd examples/angular typecheck` passes
- [ ] 2.2 Add a Playwright test in `examples/angular/e2e/` that opens a DOCX containing `{{ person }}`, enters `JOÃO` in the panel, clicks replace, verifies `JOÃO` renders on the page, and verifies undo restores `{{ person }}`; verify with `bun run test:e2e:angular` after an example build

## 3. Integration checks

- [ ] 3.1 Run `bun run lint`, `bun run typecheck`, `bun run test:angular`, and `openspec validate angular-document-keywords --strict`, and verify all pass against the active baseline
