## 1. Model and detection

- [x] 1.1 TOC instruction parser (`\o`, `\h`, `\n`) with bounds and preserve-unknown
- [x] 1.2 Cross-paragraph TOC detection (SDT-wrapped + bare)
- [x] 1.3 Bookmark ensure + entry paragraph builders
- [x] 1.4 `replaceTocResult` / `rewriteTocPageNumbers` TreeDocOps + lock/bound validation
- [x] 1.5 Tests: detect, generate, bounds, locks. `core` has no unit tests, so cover these through the editor API in Angular specs (`packages/angular/src/**/*.spec.ts`) or browser tests (`examples/angular/e2e`)

## 2. Pipeline and surface

- [x] 2.1 Surface `refreshToc` orchestration with layout flush and ≤3 page passes
- [x] 2.2 Wire `EditorCommands.refreshToc` (+ additive `mode`) and `isInsideToc`
- [x] 2.3 Undo: two history entries for entire mode (one more entry for each extra page pass, at most `TOC_MAX_PAGE_PASSES`)
- [x] 2.4 Tests: pagination shift, page rewrite, undo, persistence. Cover these through the editor API in Angular specs or browser tests, as in 1.5
- [x] 2.5 Wire `insert.toc` to an SDT-wrapped generated TOC with command, undo, and adapter tests

## 3. Chrome and docs

- [x] 3.1 Add TOC right-click update menu, shared boundary chrome, and snap navigation
- [x] 3.2 i18n strings in all locales (no nulls)
- [x] 3.3 ~~word-features TOC claim + changeset~~ Not applicable: this checkout has no `docs/site/data/word-features.ts` and no `.changeset` directory
- [x] 3.4 OpenSpec validate `--strict`; focused tests + typecheck
