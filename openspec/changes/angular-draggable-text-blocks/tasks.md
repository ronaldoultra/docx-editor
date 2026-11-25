# Tasks

## 1. Dependencies and i18n catalog keys

- [x] 1.1 Add `@angular/cdk` to `packages/angular/package.json`: `^19.0.0 || ^20.0.0` in `peerDependencies` and `~20.2.0` in `devDependencies` (the latest CDK 20 line is 20.2)
- [x] 1.2 Add `@angular/cdk` `~20.2.0` to `dependencies` in `examples/angular/package.json`
- [x] 1.3 Run `bun install` and verify that the `bun.lock` diff adds only `@angular/cdk` and its own dependencies
- [x] 1.4 Add the `textBlocks.*` keys (`title`, `ariaLabel`, `openPane`, `closePane`, `filterPlaceholder`, `empty`, `noMatches`, `insertHint`, `kind.*`, `dropErrors.*`) to `packages/core/src/i18n/en.json`
- [x] 1.5 Run `bun run i18n:fix` to mirror the new keys as `null` into the other locales
- [x] 1.6 Fill the Portuguese strings for the `textBlocks.*` keys in `packages/core/src/i18n/pt-BR.json`
- [x] 1.7 Verify that `bun run i18n:validate` passes and that `git diff --stat packages/core` shows only the i18n JSON catalogs

## 2. Library primitives and `<docx-editor-text-blocks>` pane

- [x] 2.1 Add `DocxTextBlockKind`, `DocxTextBlock`, `DocxTextBlockDropReason`, `DocxTextBlockInvalidRect`, `DocxTextBlockDropTarget`, `DocxTextBlockInsertResult`, `DocxTextBlockInsertEvent`, `evaluateTextBlockDropTarget`, `insertDocxTextBlock`, and `insertDocxTextBlockAtPoint` in `packages/angular/src/lib/text-blocks/text-block-insert.ts`, with `@public` TSDoc tags, host-document lookup (no global `document`), selection restoration on refusal, and verify `bun run typecheck` passes
- [x] 2.2 Add `DocxEditorTextBlockDropOverlayComponent` (rendering the invalid `invalidRect` highlight box and accessible `role="status"` badge using `--doc-*` tokens and `pointer-events: none`) in `packages/angular/src/lib/text-blocks/text-block-drop-overlay.component.ts`
- [x] 2.3 Add `DocxTextBlockCardDirective` (`ng-template[docxTextBlockCard]`), `DocxEditorTextBlocksOptions`, and `DocxEditorTextBlocksComponent` (`<docx-editor-text-blocks>`) in `packages/angular/src/lib/text-blocks/text-blocks.component.ts`, modeled on `DocxEditorNavigationComponent` (toggle button, controlled/uncontrolled `open`, `side`, `paneWidth`, search filter, `--doc-*` styling, dark/RTL support, `cdkDropList` + `cdkDrag` + `cdkDragPreview`, `cdkDragMoved` live invalid feedback, `cdkDragEnded` drop insertion, and click/keyboard insertion)
- [ ] 2.4 Wire `[textBlocks]`, `(textBlockInsert)`, `insertTextBlock`, `insertTextBlockAtPoint`, and `captureTextBlockFromSelection` into `packages/angular/src/lib/docx-editor.component.ts` (keeping `docx-editor.component.ts` under the 1000-line cap)
- [ ] 2.5 Export all new public symbols from `packages/angular/src/public-api.ts` and verify `bun run check:angular-release-tags` passes
- [ ] 2.6 Add `packages/angular/src/lib/text-blocks/text-blocks.spec.ts` covering: `<docx-editor [textBlocks]="blocks" />` rendering host-supplied cards and updating reactively; pane omitted when `[textBlocks]` is absent or `false`; `<docx-editor-text-blocks>` controlled/uncontrolled open, filter, and custom `docxTextBlockCard` template; `'textbox'` insertion with single-line and multiline (`\n`) text; `'flow'` insertion with HTML sanitization (`<script>`, `onclick`, `javascript:`); `evaluateTextBlockDropTarget` for `outsidePage`, `readOnly`, `suggestingMode`, `nonBodyStory`, and `insideTable` (with `invalidRect` overlay rendering and cleanup); `insertDocxTextBlockAtPoint` restoring selection on refusal; `captureTextBlockFromSelection`; `(textBlockInsert)` emission; and zoneless execution. Verify with `bun run test:angular`
- [ ] 2.7 Build `@docx-editor.dev/core` (for updated i18n dist) and `@docx-editor.dev/angular` (`bun run build:packages`), refresh the Angular API snapshot (`node scripts/api-extractor.mjs --package @docx-editor.dev/angular --local`), and verify `node scripts/api-extractor.mjs --package @docx-editor.dev/angular` passes
- [ ] 2.8 Document `<docx-editor [textBlocks]="..." />` and `<docx-editor-text-blocks>` in `packages/angular/README.md` with an external-host usage example, and verify the sample compiles as written

## 3. Example app demonstrating external-host consumption

- [ ] 3.1 Add starter Portuguese form blocks in `examples/angular/src/app/text-blocks/sample-text-blocks.ts`; update `examples/angular/src/app/app.component.ts` to own the blocks signal (plus a quick host control to add a block or capture the current selection) and pass `[textBlocks]="{ blocks: textBlocks(), defaultOpen: true }"` and `(textBlockInsert)` to `<docx-editor>`, and mount `<docx-editor-text-blocks>` in `examples/angular/src/app/composed/composed-editor.component.ts`; verify `bun run --cwd examples/angular typecheck` passes
- [ ] 3.2 Add a Playwright test in `examples/angular/e2e/` that opens the text-blocks pane on `<docx-editor>`, drags a host-supplied card over an invalid area to verify the invalid overlay appears, drops it onto a valid body paragraph on page 1, and verifies the inserted text box, text, and `(textBlockInsert)` status; verify with `bun run test:e2e:angular` after an example build

## 4. Integration checks

- [ ] 4.1 Run `bun run lint`, `bun run typecheck`, `bun run test:angular`, `bun run api:check`, `bun run check:angular-release-tags`, `bun run i18n:validate`, and `openspec validate angular-draggable-text-blocks --strict`, and verify all pass against the active baseline with zero engine code changes in `packages/core`
