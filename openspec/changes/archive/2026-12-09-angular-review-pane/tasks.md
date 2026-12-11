# Tasks

## 1. Hide the comment chrome

- [x] 1.1 Set `defaultToolbar: false` on the `comments` control in `packages/core/src/editor/review-chrome-controls.ts`, with a comment that names this change; verify `bun run build:packages` passes and `node local/test-angular-quiet.mjs` passes with no spec edits
- [x] 1.2 Remove Previous change, Next change, Accept all, Reject all, and their separator from the Review menu in `CHROME_MENUS` (`packages/core/src/editor/chrome-controls.ts`); filter Suggesting out of the editing mode menu (`MENU_OPTIONS` in `packages/angular/src/lib/toolbar/toolbar-editing-mode.component.ts`) while the trigger still shows it; drop the "Sugestões" option of the composed example; update `toolbar-pickers.spec.ts` (two Suggesting specs skipped until 7.2) and `examples/angular/e2e/editor.e2e.ts`; verify `bun run lint`, `node local/test-angular-quiet.mjs`, and the `editor.e2e.ts` tests pass
- [x] 1.3 Remove Compare documents and its separator from the Review menu in `CHROME_MENUS`, and remove the Markup options submenu (with its Reviewers row) from the Review menu template in `packages/angular/src/lib/menu/menu.component.ts`; replace the Markup options spec in `menu-bar.spec.ts` with one that checks every hidden Review row; verify `bun run build:packages`, `bun run lint`, and `node local/test-angular-quiet.mjs` pass
- [x] 1.4 Remove the Revision markup options row (`review.revisionMarkup`) and its separator from the Review menu in `CHROME_MENUS`, and add it to the hidden rows that `menu-bar.spec.ts` checks; verify `bun run build:packages`, `bun run lint`, and `node local/test-angular-quiet.mjs` pass
- [x] 1.5 Add specs that pin the hidden state: the packaged toolbar has no `[data-slot="review.comments"]`, the context menu has no Add comment row with a review module and no pane, and a host toolbar that places `review.comments` still shows it; verify `node local/test-angular-quiet.mjs src/lib/toolbar src/lib/context-menu` passes

## 2. Core review module

- [x] 2.1 Add `createReviewModule(options?)` in `packages/core/src/editor/review-module.ts`: wrap `collectReviewItems`, build `revisionItemsOfParagraph` from `revisionItemsOf` filtered by paragraph id, and default `displayModes` to `all-markup`, `simple-markup`, `proposed`, and `original`; export it from the `editor` entry with `@public` TSDoc; verify `bun run build:packages` passes
- [x] 2.2 Add an Angular spec that creates the editor with `createReviewModule()` and checks the `core-review-module` scenarios: queue order for two comments and three tracked changes, a suggesting-mode insertion in `getReviewItems()`, the four display modes, and Accept all; verify `node local/test-angular-quiet.mjs src/lib/review` passes
- [x] 2.3 Replace `examples/angular/src/app/review-module.ts` with `createReviewModule()` in `app.component.ts` and `composed/composed-editor.component.ts`; verify `bun run --cwd examples/angular typecheck` passes and Next change moves to a tracked change (task 1.2 hides the Review menu row until 7.2, so `review-module.spec.ts` runs `navigateReviewChange` instead)

## 3. Review pane frame

- [x] 3.1 Add the review pane classes and `--doc-*` tokens (pane, card, active card, resolved card, composer, empty state) to `packages/core/src/styles/editor.css`, with no hex or rgba values; verify `bun run build:packages` passes and `bun run lint` reports no error
- [x] 3.2 Add the pure placement function `layoutReviewCards(items, heights, gap)` in `packages/angular/src/lib/review/review-card-layout.ts` and its spec: anchors on one line, `anchorY` null, document order, and linear cost; verify `node local/test-angular-quiet.mjs src/lib/review` passes
- [x] 3.3 Add the public `<docx-editor-review-pane>` in `packages/angular/src/lib/review/review-pane.component.ts`: register with `ReviewRailContext`, read `getReviewItems()` on the review revision counter, follow `snapshot.reviewPaneOpen`, place cards with `layoutReviewCards`, render the empty state, and render only cards near the viewport; verify the Angular build passes and the file stays under 1000 lines
- [x] 3.4 Add the read-only comment and revision cards (`review-card-comment.component.ts`, `review-card-revision.component.ts`) with author, initials, date, text, replies, and the revision kind label, all through interpolation; verify `bun run lint` reports no `docx/no-html-sinks` error
- [x] 3.5 Add `review-pane.spec.ts` for the list, alignment, open-state, and markup-as-text scenarios of `specs/angular-review-pane/spec.md`, with the pane mounted inside a composed `docxEditorRoot`; verify `node local/test-angular-quiet.mjs src/lib/review` passes

## 4. Comment draft

- [x] 4.1 Add the shared `review-composer.component.ts` (text area, Save, Cancel, Escape, localized refusal line) and the draft card: register through `registerCommentDraft`, pin with `retainSelection`, anchor at `getSelectionPlacement()`, save with `addComment`, and release the pin on cancel, Escape, and destroy; verify the Angular build passes
- [x] 4.2 Add specs for the draft scenarios: comment on selected text with the configured author, cancel with no document change, viewing-mode reason in the context menu, a refused save that keeps the draft text, and the toolbar and context-menu Add comment rows that show once the pane mounts; verify `node local/test-angular-quiet.mjs src/lib/review src/lib/context-menu src/lib/toolbar` passes

## 5. Comment card actions

- [x] 5.1 Add reply, edit, resolve, reopen, and delete to the comment card through `replyToReviewItem`, `setCommentText`, `setCommentResolved`, and `deleteReviewItem`, with a confirm step before delete and the `comments.*` strings; add any new key to both `en.json` and `pt-BR.json`; verify the Angular build passes
- [x] 5.2 Add specs for reply with undo, edit, resolve and reopen, delete a thread with replies, a read-only card with no actions, and a refusal that keeps the user's text; verify `node local/test-angular-quiet.mjs src/lib/review` passes

## 6. Revision card actions and active sync

- [x] 6.1 Add accept, reject, and reply to the revision card through `acceptReviewItem`, `rejectReviewItem`, and `replyToReviewItem`; verify the Angular build passes
- [x] 6.2 Add active-item sync: a card click calls `setActiveReviewItem(key)`, the active card follows `isActive`, and it scrolls into view inside the pane only; verify the Angular build passes
- [x] 6.3 Add specs for accept a tracked insertion, reject a tracked deletion, one undo step for each, a card click that activates the range, and a caret in a tracked insertion that activates its card; verify `node local/test-angular-quiet.mjs src/lib/review` passes

## 7. Packaged editor and restore the chrome

- [x] 7.1 Add the `reviewPane` input (`boolean`, default `true`) to `DocxEditorComponent`, and mount `<docx-editor-review-pane>` in `docx-editor-side-panes.component.ts` when the engine has a review module and `reviewPane()` is not `false`; keep the keywords pane outside the review gutter; verify `docx-editor.component.ts` stays under 1000 lines and the Angular build passes
- [x] 7.2 Remove `defaultToolbar: false` from the `comments` control, return Revision markup options, Previous change, Next change, Accept all, Reject all, Compare documents, and Markup options > Reviewers to the Review menu (restore the `menu-bar.spec.ts` Markup options spec), offer Suggesting in the editing mode menu again (remove `MENU_OPTIONS`, un-skip the two `toolbar-pickers.spec.ts` specs, restore the "Sugestões" option and the suggesting e2e test), and update the specs of task 1.5 to the restored state, plus a spec for `[reviewPane]="false"` that keeps all comment chrome hidden and a spec with the keywords pane and the review pane open at once; verify `bun run build:packages` and `bun run test:angular` pass
- [x] 7.3 Export the new public symbols from `packages/angular/src/public-api.ts` and update the API snapshot (`node scripts/api-extractor.mjs --package @docx-editor.dev/angular --local`); verify the check without `--local` passes (the symbols are exported; the repository has no `scripts/api-extractor.mjs` and no API snapshot, so there was no snapshot to update)
- [x] 7.4 Document `createReviewModule()`, `<docx-editor-review-pane>`, and the `reviewPane` input in `packages/angular/README.md`, with a sample that passes the module to `modules`; verify the sample compiles as written

## 8. Example and integration checks

- [x] 8.1 Add `examples/angular/e2e/review.e2e.ts`: suggest an edit, see its card, accept it; add a comment, reply, resolve, and delete it; and check the composed variant; verify `bun run test:e2e:angular` passes after an example build
- [x] 8.2 Run `bun run typecheck`, `bun run lint`, `bun run build:packages`, `bun run test:angular`, and `openspec validate angular-review-pane --strict`; verify each passes against the baseline of the active change

## Workflow follow-up

- Archive the change after review, then confirm that `openspec/specs/angular-review-pane/` and `openspec/specs/core-review-module/` exist.
